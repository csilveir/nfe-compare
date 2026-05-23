from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
from typing import List

try:
    import pdfplumber
except ModuleNotFoundError:
    pdfplumber = None

try:
    from openpyxl import Workbook
except ModuleNotFoundError:
    Workbook = None


@dataclass
class Produto:
    arquivo_pdf: str
    numero_nf: str
    cod_prod: str
    nome: str
    ncm: str
    un: str
    quant: Decimal
    vlr_unit: Decimal
    perc_ii: Decimal
    valor_ii: Decimal
    perc_ipi: Decimal
    base_ipi: Decimal
    perc_pis: Decimal
    base_pis: Decimal
    valor_pis: Decimal
    perc_cofins: Decimal
    base_cofins: Decimal
    valor_cofins: Decimal
    perc_icms: Decimal
    base_icms: Decimal
    valor_icms_st: Decimal
    desp_tributadas: Decimal
    v_prod: Decimal
    vlBaseII: Decimal
    vlICMS: Decimal
    vlIPI: Decimal


def parse_decimal_brl(value: str | None) -> Decimal:
    if not value:
        return Decimal("0")

    normalized = value.strip().replace(".", "").replace(",", ".")
    try:
        return Decimal(normalized)
    except InvalidOperation:
        return Decimal("0")


def normalizar_ncm(ncm: str) -> str:
    return re.sub(r"\D", "", ncm or "")


def normalizar_texto_descricao(texto: str) -> str:
    texto = re.sub(r"\s+", " ", texto).strip()
    texto = re.sub(r"\bAdi[cç][aã]o\s*:\s*\d+\b", "", texto, flags=re.IGNORECASE)
    texto = re.sub(
        r"Fiscal\s+Total\s+II\s+IPI\s+PIS\s+PIS\s+COFINS\s+COFINS\s+COFINS\s+ICMS\s+ICMS\s+ICMSTributadas\s+ST",
        "",
        texto,
        flags=re.IGNORECASE,
    )
    texto = texto.replace("decurvatura", "de curvatura")
    texto = texto.replace("deaquecimento", "de aquecimento")
    texto = re.sub(r":(?=\S)", ": ", texto)
    texto = re.sub(r"\s+", " ", texto).strip(" ,;-")
    if "Espelho" in texto:
        texto = texto[texto.find("Espelho"):].strip(" ,;-")
    return texto


def montar_descricao_item(
    linhas: List[str],
    idx_linha_item: int,
    descricao_linha_item: str,
    idx_item_anterior: int,
    idx_item_proximo: int,
) -> str:
    padrao_ncm = re.compile(r"\d{4}\.\d{2}\.\d{2}")
    padrao_inicio_item = re.compile(r"^\s*\d+\s+\S+")
    padrao_cabecalho = re.compile(
        r"^(DANFE|CHAVE|DADOS|VALOR|TOTAL|NCM|CFOP|UN|QTD|DESCRICAO|POSICAO|POSIÇÃO|FISCAL)\b",
        re.IGNORECASE,
    )
    padrao_linha_numerica = re.compile(r"^[\d\s.,%-]+$")
    padrao_referencia = re.compile(r"REFER[ÊE]NCIA\s*:", re.IGNORECASE)
    padrao_codigo_isolado = re.compile(r"^[0-9A-Z./-]{6,}$")
    padrao_adicao = re.compile(r"^Adi[cç][aã]o\s*:\s*\d+", re.IGNORECASE)

    def linha_invalida(trecho: str) -> bool:
        if not trecho:
            return True
        if padrao_ncm.search(trecho):
            return True
        if padrao_inicio_item.match(trecho):
            return True
        if padrao_cabecalho.match(trecho):
            return True
        if padrao_linha_numerica.match(trecho):
            return True
        if padrao_codigo_isolado.match(trecho):
            return True
        if padrao_adicao.match(trecho):
            return True
        return False

    partes: List[str] = []

    descricao_linha_item = descricao_linha_item.strip(" ,;-")
    if descricao_linha_item:
        partes.append(descricao_linha_item)

    # Coleta linhas anteriores do mesmo item (contexto da descricao antes do NCM).
    anteriores: List[str] = []
    limite_superior = max(idx_item_anterior + 1, idx_linha_item - 8)
    for i in range(idx_linha_item - 1, limite_superior - 1, -1):
        trecho = linhas[i].strip().strip(" ,;-")
        if linha_invalida(trecho):
            continue
        if padrao_referencia.search(trecho):
            break
        anteriores.append(trecho)

    anteriores.reverse()
    partes = anteriores + partes

    # Coleta linhas seguintes do mesmo item (continuidade da descricao apos o NCM).
    limite_inferior = min(idx_item_proximo - 1, idx_linha_item + 8)
    for i in range(idx_linha_item + 1, limite_inferior + 1):
        trecho = linhas[i].strip().strip(" ,;-")
        if linha_invalida(trecho):
            continue
        partes.append(trecho)
        if padrao_referencia.search(trecho):
            break

    # Remove duplicados mantendo ordem.
    vistos: set[str] = set()
    partes_unicas: List[str] = []
    for parte in partes:
        if parte and parte not in vistos:
            vistos.add(parte)
            partes_unicas.append(parte)

    return normalizar_texto_descricao(" ".join(partes_unicas))


def listar_pdfs(base_dir: Path) -> List[Path]:
    pasta_batch = base_dir / "batch"

    arquivos_pdf: List[Path] = []
    if pasta_batch.exists():
        arquivos_pdf.extend(sorted(pasta_batch.rglob("*.pdf")))

    # Remove duplicados mantendo ordem
    vistos: set[Path] = set()
    unicos: List[Path] = []
    for arquivo in arquivos_pdf:
        if arquivo not in vistos:
            vistos.add(arquivo)
            unicos.append(arquivo)

    return unicos


def extrair_icms_st_e_desp_tributadas(
    linhas: List[str],
    idx_linha_item: int,
    idx_item_proximo: int,
    valor_icms_bruto: str,
    valor_icms_st_bruto: str | None,
    desp_tributadas_bruto: str | None,
) -> tuple[str, str]:
    valor_icms_st = (valor_icms_st_bruto or "").strip()
    desp_tributadas = (desp_tributadas_bruto or "").strip()

    # Se os dois campos ja vieram na mesma linha, retorna direto.
    if valor_icms_st and desp_tributadas:
        return valor_icms_st, desp_tributadas

    limite = min(idx_item_proximo, idx_linha_item + 4)
    trecho = " ".join(linhas[idx_linha_item:limite])

    # Busca apenas os valores apos o Valor ICMS da linha fiscal.
    pos_valor_icms = trecho.find(valor_icms_bruto)
    trecho_pos_icms = trecho[pos_valor_icms + len(valor_icms_bruto):] if pos_valor_icms >= 0 else trecho
    valores = re.findall(r"\d+[\.,]\d+", trecho_pos_icms)

    if not valor_icms_st and len(valores) >= 1:
        valor_icms_st = valores[0]
    if not desp_tributadas and len(valores) >= 2:
        desp_tributadas = valores[1]

    if not valor_icms_st:
        valor_icms_st = "0"
    if not desp_tributadas:
        desp_tributadas = "0"

    return valor_icms_st, desp_tributadas


def ler_produtos_pdf(pdf_path: Path) -> List[Produto]:
    if pdfplumber is None:
        raise RuntimeError(
            "A biblioteca 'pdfplumber' nao esta instalada. "
            "Instale com: .venv/bin/python -m pip install pdfplumber"
        )

    # Captura os campos fiscais da linha do item no espelho PDF.
    # Estrutura esperada:
    # <item> <cod_prod> <descricao> <NCM> <UN> <Quant> <Vlr.Unit> <Valor>
    # <%II> <BaseII> <ValorII> <%IPI> <BaseIPI> <ValorIPI>
    # <%PIS> <BasePIS> <ValorPIS> <%COFINS> <BaseCOFINS> <ValorCOFINS>
    # <%ICMS> <BaseICMS> <ValorICMS> <ValorICMSST> <Desp.Tributadas>
    padrao_item = re.compile(
            r"^\s*\d+\s+(\S+)\s+(.*?)\s*(\d{4}\.\d{2}\.\d{2})\s+([A-Z]{1,4})\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)(?:\s+([\d.,]+)\s+([\d.,]+))?"
    )
    padrao_numero_nf = re.compile(r"Nota Fiscal\s*n[°ºo]?\s*(\d+)", re.IGNORECASE)

    produtos: List[Produto] = []
    numero_nf = ""

    with pdfplumber.open(pdf_path) as pdf:
        if pdf.pages:
            cabecalho = pdf.pages[0].extract_text() or ""
            match_nf = padrao_numero_nf.search(cabecalho)
            if match_nf:
                numero_nf = match_nf.group(1).strip()

        for page in pdf.pages:
            texto = page.extract_text() or ""
            linhas = texto.splitlines()
            itens_encontrados: List[tuple[int, re.Match[str]]] = []
            for idx_linha, linha in enumerate(linhas):
                item_match = padrao_item.search(linha)
                if item_match:
                    itens_encontrados.append((idx_linha, item_match))

            for idx_item, (idx_linha, item_match) in enumerate(itens_encontrados):
                (
                    codigo_produto,
                    descricao_bruta,
                    ncm_bruto,
                    un_bruto,
                    quant_bruto,
                    vlr_unit_bruto,
                    valor_total_bruto,
                    perc_ii_bruto,
                    base_ii_bruto,
                    valor_ii_bruto,
                    perc_ipi_bruto,
                    base_ipi_bruto,
                    valor_ipi_bruto,
                    perc_pis_bruto,
                    base_pis_bruto,
                    valor_pis_bruto,
                    perc_cofins_bruto,
                    base_cofins_bruto,
                    valor_cofins_bruto,
                    perc_icms_bruto,
                    base_icms_bruto,
                    icms_bruto,
                    valor_icms_st_bruto,
                ) = item_match.groups()
                desp_tributadas_bruto = ""

                idx_item_anterior = itens_encontrados[idx_item - 1][0] if idx_item > 0 else -1
                idx_item_proximo = (
                    itens_encontrados[idx_item + 1][0]
                    if idx_item + 1 < len(itens_encontrados)
                    else len(linhas)
                )
                descricao = montar_descricao_item(
                    linhas,
                    idx_linha,
                    descricao_bruta,
                    idx_item_anterior,
                    idx_item_proximo,
                )
                if re.search(r"Refer[ÊE]ncia\s*:\s*$", descricao, re.IGNORECASE):
                    descricao = f"{descricao} {codigo_produto}".strip()

                valor_icms_st_final, desp_tributadas_final = extrair_icms_st_e_desp_tributadas(
                    linhas,
                    idx_linha,
                    idx_item_proximo,
                    icms_bruto,
                    valor_icms_st_bruto,
                    desp_tributadas_bruto,
                )

                produtos.append(
                    Produto(
                        arquivo_pdf=pdf_path.name,
                        numero_nf=numero_nf,
                        cod_prod=codigo_produto,
                        nome=descricao,
                        ncm=ncm_bruto,
                        un=un_bruto,
                        quant=parse_decimal_brl(quant_bruto),
                        vlr_unit=parse_decimal_brl(vlr_unit_bruto),
                        v_prod=parse_decimal_brl(valor_total_bruto),
                        perc_ii=parse_decimal_brl(perc_ii_bruto),
                        valor_ii=parse_decimal_brl(valor_ii_bruto),
                        perc_ipi=parse_decimal_brl(perc_ipi_bruto),
                        base_ipi=parse_decimal_brl(base_ipi_bruto),
                        perc_pis=parse_decimal_brl(perc_pis_bruto),
                        base_pis=parse_decimal_brl(base_pis_bruto),
                        vlIPI=parse_decimal_brl(valor_ipi_bruto),
                        valor_pis=parse_decimal_brl(valor_pis_bruto),
                        perc_cofins=parse_decimal_brl(perc_cofins_bruto),
                        base_cofins=parse_decimal_brl(base_cofins_bruto),
                        valor_cofins=parse_decimal_brl(valor_cofins_bruto),
                        perc_icms=parse_decimal_brl(perc_icms_bruto),
                        base_icms=parse_decimal_brl(base_icms_bruto),
                        vlICMS=parse_decimal_brl(icms_bruto),
                        valor_icms_st=parse_decimal_brl(valor_icms_st_final),
                        desp_tributadas=parse_decimal_brl(desp_tributadas_final),
                        vlBaseII=parse_decimal_brl(base_ii_bruto)
                    )
                )

    return produtos


def gerar_excel_produtos_ncm(produtos: List[Produto], ncm_alvo: str, arquivo_saida: Path) -> int:
    if Workbook is None:
        raise RuntimeError(
            "A biblioteca 'openpyxl' nao esta instalada. "
            "Instale com: .venv/bin/python -m pip install openpyxl"
        )

    alvo_normalizado = normalizar_ncm(ncm_alvo)
    produtos_filtrados = [
        p for p in produtos if normalizar_ncm(p.ncm) == alvo_normalizado
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "Produtos NCM"

    ws.append(
        [
            "Arquivo PDF",
            "Numero NF",
            "Cod. Prod.",
            "Descricao",
            "NCM",
            "Un.",
            "Quant",
            "Vlr. Unit.",
            "Valor",
            "% II",
            "Base II",
            "Valor II",
            "% IPI",
            "Base IPI",
            "Valor IPI",
            "% PIS",
            "Base PIS",
            "Valor PIS",
            "% COFINS",
            "Base COFINS",
            "Valor COFINS",
            "% ICMS",
            "Base ICMS",
            "Valor ICMS",
            "Valor ICMS ST",
            "Desp. Tributadas",
        ]
    )

    for produto in produtos_filtrados:
        ws.append(
            [
                produto.arquivo_pdf,
                produto.numero_nf,
                produto.cod_prod,
                produto.nome,
                produto.ncm,
                produto.un,
                float(produto.quant),
                float(produto.vlr_unit),
                float(produto.v_prod),
                float(produto.perc_ii),
                float(produto.vlBaseII),
                float(produto.valor_ii),
                float(produto.perc_ipi),
                float(produto.base_ipi),
                float(produto.vlIPI),
                float(produto.perc_pis),
                float(produto.base_pis),
                float(produto.valor_pis),
                float(produto.perc_cofins),
                float(produto.base_cofins),
                float(produto.valor_cofins),
                float(produto.perc_icms),
                float(produto.base_icms),
                float(produto.vlICMS),
                float(produto.valor_icms_st),
                float(produto.desp_tributadas),
            ]
        )

    arquivo_saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(arquivo_saida)
    return len(produtos_filtrados)


def main() -> None:
    base_dir = Path(__file__).parent
    ncm_alvo = "7009.10.00"

    arquivos_pdf = listar_pdfs(base_dir)
    if not arquivos_pdf:
        print("Nenhum PDF encontrado na pasta batch/.")
        return

    todos_produtos: List[Produto] = []
    for arquivo_pdf in arquivos_pdf:
        print(f"Lendo PDF: {arquivo_pdf}")
        produtos_pdf = ler_produtos_pdf(arquivo_pdf)
        todos_produtos.extend(produtos_pdf)
        print(f"  Produtos encontrados neste arquivo: {len(produtos_pdf)}")

    print(f"PDFs lidos: {len(arquivos_pdf)}")
    print(f"Produtos extraidos: {len(todos_produtos)}")

    arquivo_excel = base_dir / "produtos_ncm_7009_10_00.xlsx"
    qtd_linhas = gerar_excel_produtos_ncm(todos_produtos, ncm_alvo, arquivo_excel)

    if qtd_linhas == 0:
        print(f"NCM {ncm_alvo} nao encontrado.")
        print(f"Excel unico gerado com cabecalho e 0 linha(s): {arquivo_excel.resolve()}")
    else:
        print(f"NCM {ncm_alvo} encontrado.")
        print(f"Excel unico gerado com {qtd_linhas} linha(s): {arquivo_excel.resolve()}")


if __name__ == "__main__":
    main()
