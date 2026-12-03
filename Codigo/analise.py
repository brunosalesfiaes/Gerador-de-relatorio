import re
import statistics
import tempfile
import unicodedata
from pathlib import Path

import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


PASTA_PDFS = Path(__file__).resolve().parent.parent
ARQUIVO_EXCEL = PASTA_PDFS / "relatorio_pendencias.xlsx"

CAMPOS = {
    "Item": (
        "Descrição do item",
        "Descrição",
        "Produto",
        "Material",
        "Item",
    ),
    "Quantidade": ("Quantidade", "Qtd", "Qtde"),
    "Código do item": (
        "Código do item",
        "Código material",
        "Código",
        "Cod. item",
    ),
    "Nome do paciente": ("Nome do paciente", "Paciente"),
    "Movimento": (
        "Número do movimento",
        "Numero do movimento",
        "Nº movimento",
        "N° movimento",
        "Movimento",
    ),
    "Data da pendência": (
        "Data da pendência",
        "Data pendência",
        "Dt. pendência",
        "Data",
    ),
}

ROTULOS_TABELA = {
    "Item": ("Descrição", "Descrição do item", "Produto", "Material"),
    "Quantidade": ("Quantidade", "Qtd", "Qtde"),
    "Código do item": ("Código", "Código do item", "Cod. item"),
}

ROTULOS_AUXILIARES = (
    "Tipo Movimento",
    "Cad",
    "Usuário",
    "Doc.",
    "Setor",
    "Profissional",
    "Empresa",
    "Justificativa",
    "Leito",
)


def normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", texto.casefold())
    texto = "".join(
        caractere for caractere in texto
        if not unicodedata.combining(caractere)
    )
    return re.sub(r"\s+", " ", texto).strip(" :-\t")


def rotulo_corresponde(texto: str, rotulo: str) -> bool:
    texto_normalizado = normalizar(texto)
    rotulo_normalizado = normalizar(rotulo)
    padrao = re.escape(texto_normalizado).replace("\ufffd", ".")
    return re.fullmatch(padrao, rotulo_normalizado) is not None


def extrair_campos(texto: str) -> dict[str, str]:
    linhas = [linha.strip() for linha in texto.splitlines()]
    rotulos = {
        normalizar(rotulo): campo
        for campo, alternativas in {
            "Nome do paciente": CAMPOS["Nome do paciente"],
            "Movimento": CAMPOS["Movimento"],
            "Data da pendência": CAMPOS["Data da pendência"],
        }.items()
        for rotulo in alternativas
    }
    resultado = {
        "Nome do paciente": "",
        "Movimento": "",
        "Data da pendência": "",
    }

    for indice, linha in enumerate(linhas):
        if not linha:
            continue

        rotulo, separador, valor_inline = linha.partition(":")
        texto_rotulo = rotulo if separador else linha
        campo = rotulos.get(normalizar(texto_rotulo))
        if campo is None:
            campo = next(
                (
                    campo_candidato
                    for rotulo_candidato, campo_candidato in rotulos.items()
                    if rotulo_corresponde(texto_rotulo, rotulo_candidato)
                ),
                None,
            )
        if campo is None or resultado[campo]:
            continue

        if separador and valor_inline.strip():
            resultado[campo] = valor_inline.strip()
            continue

        proximo_indice = indice + 1
        while proximo_indice < len(linhas) and not linhas[proximo_indice]:
            proximo_indice += 1

        if proximo_indice < len(linhas):
            valor = linhas[proximo_indice]
            valor_rotulo = valor.partition(":")[0]
            if (
                normalizar(valor) not in rotulos
                and not any(
                    rotulo_corresponde(valor_rotulo, rotulo)
                    for rotulo in (*rotulos, *ROTULOS_AUXILIARES)
                )
            ):
                valor = valor.strip(" :-\t")
                if campo == "Nome do paciente":
                    valor = re.split(
                        r"\s{2,}Conv\b",
                        valor,
                        maxsplit=1,
                        flags=re.IGNORECASE,
                    )[0].strip()
                resultado[campo] = valor

    return resultado


def localizar_rotulo(
    palavras: list[tuple],
    rotulos: tuple[str, ...],
) -> tuple | None:
    for palavra in palavras:
        texto = palavra[4].strip(" :;,.")
        if any(rotulo_corresponde(texto, rotulo) for rotulo in rotulos):
            return palavra
    return None


def agrupar_linhas(palavras: list[tuple]) -> list[list[tuple]]:
    linhas: list[list[tuple]] = []
    for palavra in sorted(palavras, key=lambda item: (item[1], item[0])):
        if not linhas:
            linhas.append([palavra])
            continue

        centro_atual = statistics.mean(item[1] for item in linhas[-1])
        if abs(palavra[1] - centro_atual) <= 2.5:
            linhas[-1].append(palavra)
        else:
            linhas.append([palavra])
    return linhas


def extrair_itens_pagina(pagina: pymupdf.Page) -> list[dict[str, str]]:
    palavras = pagina.get_text("words")
    cabecalhos = {
        campo: localizar_rotulo(palavras, rotulos)
        for campo, rotulos in ROTULOS_TABELA.items()
    }
    if any(cabecalho is None for cabecalho in cabecalhos.values()):
        return []

    codigo = cabecalhos["Código do item"]
    descricao = cabecalhos["Item"]
    quantidade = cabecalhos["Quantidade"]
    leito = localizar_rotulo(palavras, ("Leito",))
    inicio_tabela = max(cabecalho[3] for cabecalho in cabecalhos.values())
    if leito is not None:
        inicio_tabela = max(inicio_tabela, leito[3])

    faixa_cabecalho = [
        palavra
        for palavra in palavras
        if inicio_tabela - 18 <= palavra[1] <= inicio_tabela + 2
    ]
    limites_colunas = sorted(
        palavra[0]
        for palavra in faixa_cabecalho
        if palavra[0] > descricao[0] + 2
    )
    limite_descricao = next(
        (x for x in limites_colunas if x < quantidade[0]),
        quantidade[0],
    )
    limite_quantidade = (
        leito[0]
        if leito is not None and leito[0] > quantidade[0]
        else quantidade[0] + 80
    )

    itens = []
    for linha in agrupar_linhas(palavras):
        y = statistics.mean(palavra[1] for palavra in linha)
        if y <= inicio_tabela + 2 or y > inicio_tabela + 100:
            continue

        palavras_codigo = [
            palavra[4]
            for palavra in linha
            if codigo[0] - 3 <= palavra[0] < descricao[0] - 2
        ]
        palavras_descricao = [
            palavra[4]
            for palavra in linha
            if descricao[0] - 2 <= palavra[0] < limite_descricao - 2
        ]
        palavras_quantidade = [
            palavra[4]
            for palavra in linha
            if quantidade[0] - 2 <= palavra[0] < limite_quantidade - 2
        ]

        codigo_item = " ".join(palavras_codigo).strip()
        item = " ".join(palavras_descricao).strip()
        quantidade_texto = " ".join(palavras_quantidade).strip()
        valores_quantidade = re.findall(r"\d+(?:[.,]\d+)?", quantidade_texto)
        if not codigo_item or not valores_quantidade:
            continue

        itens.append({
            "Item": item,
            "Quantidade": valores_quantidade[0],
            "Código do item": codigo_item,
        })

    return itens


def processar_documentos() -> list[dict[str, str]]:
    arquivos = sorted(
        caminho
        for caminho in PASTA_PDFS.rglob("*.pdf")
        if caminho.resolve() != ARQUIVO_EXCEL.resolve()
    )
    if not arquivos:
        raise FileNotFoundError(f"Nenhum PDF encontrado em: {PASTA_PDFS}")

    registros = []
    for arquivo in arquivos:
        try:
            with pymupdf.open(arquivo) as documento:
                texto = "\n".join(
                    pagina.get_text("text") for pagina in documento
                )
                itens = [
                    item
                    for pagina in documento
                    for item in extrair_itens_pagina(pagina)
                ]
        except Exception as erro:
            raise RuntimeError(
                f"Não foi possível ler o arquivo {arquivo.name}: {erro}"
            ) from erro

        campos_documento = extrair_campos(texto)
        if not itens:
            itens = [{"Item": "", "Quantidade": "", "Código do item": ""}]

        for item in itens:
            registro = {**item, **campos_documento}
            registro["Arquivo PDF"] = arquivo.name
            registros.append(registro)

    return registros


def gerar_excel(registros: list[dict[str, str]]) -> None:
    colunas = [*CAMPOS, "Arquivo PDF"]
    planilha = Workbook()
    aba = planilha.active
    aba.title = "Pendências"
    aba.append(colunas)

    for registro in registros:
        aba.append([registro.get(coluna, "") for coluna in colunas])

    for celula in aba[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor="1F4E78")

    aba.freeze_panes = "A2"
    aba.auto_filter.ref = aba.dimensions

    if registros:
        tabela = Table(displayName="TabelaPendencias", ref=aba.dimensions)
        tabela.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        aba.add_table(tabela)

    for indice, coluna in enumerate(colunas, start=1):
        maior_valor = max(
            len(str(aba.cell(linha, indice).value or ""))
            for linha in range(1, aba.max_row + 1)
        )
        aba.column_dimensions[get_column_letter(indice)].width = min(
            max(maior_valor + 2, 14), 50
        )

    arquivo_temporario = None
    try:
        with tempfile.NamedTemporaryFile(
            dir=PASTA_PDFS,
            prefix="relatorio_pendencias_",
            suffix=".tmp.xlsx",
            delete=False,
        ) as temporario:
            arquivo_temporario = Path(temporario.name)

        planilha.save(arquivo_temporario)
        arquivo_temporario.replace(ARQUIVO_EXCEL)
    finally:
        if arquivo_temporario is not None and arquivo_temporario.exists():
            arquivo_temporario.unlink()


def main() -> None:
    registros = processar_documentos()
    gerar_excel(registros)

    arquivos_processados = {
        registro["Arquivo PDF"] for registro in registros
    }
    incompletos = sum(
        any(not registro[campo] for campo in CAMPOS)
        for registro in registros
    )
    print(f"PDFs processados: {len(arquivos_processados)}")
    print(f"Itens registrados: {len(registros)}")
    print(f"Registros com campos não identificados: {incompletos}")
    print(f"Planilha salva em: {ARQUIVO_EXCEL}")


if __name__ == "__main__":
    main()
