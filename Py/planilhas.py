"""
Lê todos os relatórios Excel existentes na pasta Py e gera um único JSON
consolidado, agrupando as tarifas pelo número da linha.

Cada tarifa no JSON contém somente:
- Seção de Origem
- Seção de Destino
- Valor

O número da linha fica como agrupador do JSON, por exemplo:
{
  "200": [
    {
      "Seção de Origem": "Recife",
      "Seção de Destino": "Goiana",
      "Valor": 20.0
    }
  ]
}

Como usar:
    py planilhas.py

Dependência:
    py -m pip install openpyxl
"""

# argparse não é necessário nesta versão, pois o script processa
# automaticamente todos os arquivos Excel da pasta Py.
import json

# re será usado para extrair o número da linha do texto
# "Linha: 200 - Recife X Goiana" existente no relatório.
import re

# sys permite encerrar o programa com código de erro.
import sys

# Decimal converte valores monetários com segurança.
# InvalidOperation identifica textos que não representam números.
from decimal import Decimal, InvalidOperation

# Path facilita localizar as pastas e os arquivos do projeto.
from pathlib import Path

# load_workbook abre e lê arquivos Excel.
from openpyxl import load_workbook


# ============================================================
# 1. DEFINIÇÃO DAS PASTAS DO PROJETO
# ============================================================

# __file__ representa o caminho deste próprio script.
# resolve() transforma esse caminho em um caminho absoluto.
# parent retorna a pasta onde planilhas.py está salvo.
PASTA_SCRIPT = Path(__file__).resolve().parent

# A pasta do projeto é a pasta acima de Py.
# Exemplo: Rodotur Site/
PASTA_PROJETO = PASTA_SCRIPT.parent

# Os relatórios Excel serão procurados dentro da pasta Py.
PASTA_RELATORIOS = PASTA_SCRIPT

# O JSON final será salvo na pasta dados, na raiz do site.
# Exemplo: Rodotur Site/dados/tarifas.json
PASTA_DADOS = PASTA_PROJETO / "dados"

# Define o caminho completo do arquivo JSON de saída.
ARQUIVO_JSON = PASTA_DADOS / "tarifas.json"


# ============================================================
# 2. NORMALIZAÇÃO DOS TEXTOS
# ============================================================

def normalizar_texto(valor):
    """Remove espaços desnecessários e transforma o conteúdo em texto."""

    # Células vazias do Excel podem ser retornadas como None.
    if valor is None:
        return ""

    # Converte para texto, remove espaços das extremidades
    # e reduz vários espaços internos para apenas um.
    return " ".join(str(valor).strip().split())


# ============================================================
# 3. IDENTIFICAÇÃO DO NÚMERO DA LINHA NO RELATÓRIO
# ============================================================

def identificar_linha(ws):
    """Procura no conteúdo da planilha algo como 'Linha: 200'."""

    # Expressão regular que procura a palavra Linha,
    # seguida de dois-pontos e um número.
    # IGNORECASE permite reconhecer também 'LINHA' ou 'linha'.
    padrao = re.compile(r"\blinha\s*:\s*(\d+)\b", re.IGNORECASE)

    # Percorre as primeiras 20 linhas, onde normalmente
    # ficam o título e a identificação da linha do relatório.
    for linha in ws.iter_rows(
        min_row=1,
        max_row=20,
        values_only=True
    ):

        # Percorre cada célula da linha.
        for celula in linha:

            # Normaliza o conteúdo para facilitar a busca.
            texto = normalizar_texto(celula)

            # Ignora células vazias.
            if not texto:
                continue

            # Procura o padrão "Linha: número" no texto.
            correspondencia = padrao.search(texto)

            # Se encontrou, retorna somente o número da linha.
            if correspondencia:
                return correspondencia.group(1)

    # Se não encontrar a identificação, retorna None.
    return None


# ============================================================
# 4. LOCALIZAÇÃO DO CABEÇALHO DAS TARIFAS
# ============================================================

def localizar_cabecalho(ws):
    """Localiza as colunas de origem, destino e valor."""

    # Percorre todas as linhas até encontrar o cabeçalho.
    for numero_linha, linha in enumerate(
        ws.iter_rows(values_only=True),
        start=1
    ):

        # Normaliza todos os títulos e converte para minúsculas.
        valores = [
            normalizar_texto(celula).casefold()
            for celula in linha
        ]

        # Confirma que a linha contém os títulos esperados.
        if (
            "seção de origem" in valores
            and "seção de destino" in valores
            and "valor" in valores
        ):

            # O relatório utiliza cabeçalhos mesclados.
            # Por isso, o nome da seção fica na coluna seguinte
            # ao título "Seção de Origem" ou "Seção de Destino".
            origem_idx = valores.index("seção de origem") + 1
            destino_idx = valores.index("seção de destino") + 1

            # A coluna Valor não é mesclada com a coluna de dados.
            valor_idx = valores.index("valor")

            # Retorna a linha do cabeçalho e os índices das colunas.
            return (
                numero_linha,
                origem_idx,
                destino_idx,
                valor_idx
            )

    # Informa que o formato da planilha não foi reconhecido.
    raise ValueError(
        "Cabeçalho não encontrado. Verifique as colunas "
        "'Seção de Origem', 'Seção de Destino' e 'Valor'."
    )


# ============================================================
# 5. CONVERSÃO DO VALOR DA TARIFA
# ============================================================

def converter_valor(valor):
    """Converte valores do Excel ou textos brasileiros para número."""

    # Rejeita células vazias.
    if valor is None or str(valor).strip() == "":
        raise ValueError("Valor vazio")

    # Se o Excel já fornecer um número, converte diretamente.
    if isinstance(valor, (int, float, Decimal)):
        return float(valor)

    # Transforma o conteúdo em texto e remove símbolo monetário
    # e espaços desnecessários.
    texto = str(valor).strip().replace("R$", "").replace(" ", "")

    # Se houver vírgula, considera o padrão brasileiro:
    # 1.234,56 passa a ser 1234.56.
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")

    # Tenta converter o texto para Decimal.
    try:
        numero = Decimal(texto)

    # Se não for um número válido, informa o erro.
    except InvalidOperation as erro:
        raise ValueError(f"Valor inválido: {valor!r}") from erro

    # Retorna o valor numérico.
    return float(numero)


# ============================================================
# 6. PROCESSAMENTO DE UM RELATÓRIO EXCEL
# ============================================================

def processar_relatorio(arquivo_excel):
    """Lê um relatório e retorna a linha e suas tarifas."""

    # Abre o Excel em modo somente leitura.
    # data_only=True lê resultados armazenados de fórmulas.
    # read_only=True reduz o consumo de memória.
    workbook = load_workbook(
        arquivo_excel,
        data_only=True,
        read_only=True
    )

    # Dicionário que guardará as tarifas sem duplicidade.
    tarifas_por_trecho = {}

    # Contadores para apresentar o resultado do processamento.
    linhas_analisadas = 0
    linhas_descartadas = 0

    # Armazena a identificação da linha encontrada no relatório.
    numero_linha = None

    # Percorre as abas do Excel.
    for ws in workbook.worksheets:

        # Tenta identificar a linha pelo texto do relatório.
        if numero_linha is None:
            numero_linha = identificar_linha(ws)

        # Tenta localizar os cabeçalhos necessários.
        try:
            (
                linha_cabecalho,
                origem_idx,
                destino_idx,
                valor_idx
            ) = localizar_cabecalho(ws)

        # Se a aba não possuir o cabeçalho, passa para a próxima.
        except ValueError:
            continue

        # Lê os registros que aparecem abaixo do cabeçalho.
        for linha in ws.iter_rows(
            min_row=linha_cabecalho + 1,
            values_only=True
        ):

            # Obtém a seção de origem.
            origem = normalizar_texto(
                linha[origem_idx]
                if origem_idx < len(linha)
                else None
            )

            # Obtém a seção de destino.
            destino = normalizar_texto(
                linha[destino_idx]
                if destino_idx < len(linha)
                else None
            )

            # Obtém o valor bruto da tarifa.
            valor_bruto = (
                linha[valor_idx]
                if valor_idx < len(linha)
                else None
            )

            # Ignora registros sem origem, destino ou valor.
            if not origem or not destino or valor_bruto is None:
                continue

            # Conta o registro que será validado.
            linhas_analisadas += 1

            # Tenta converter o valor para número.
            try:
                valor = converter_valor(valor_bruto)

            # Se o valor for inválido, conta e ignora o registro.
            except ValueError:
                linhas_descartadas += 1
                continue

            # Cria uma chave sem diferenciar letras maiúsculas
            # e minúsculas para identificar trechos repetidos.
            chave = (
                origem.casefold(),
                destino.casefold()
            )

            # Guarda somente os três campos solicitados.
            #
            # Se o trecho aparecer novamente, a última ocorrência
            # substitui a anterior.
            tarifas_por_trecho[chave] = {
                "Seção de Origem": origem,
                "Seção de Destino": destino,
                "Valor": valor
            }

    # Fecha o arquivo Excel após a leitura.
    workbook.close()

    # Se não identificou o número da linha, não deve misturar
    # esse relatório com os demais.
    if not numero_linha:
        raise ValueError(
            f"Não foi possível identificar o número da linha em "
            f"{arquivo_excel.name}."
        )

    # Se não encontrou tarifas, informa que o relatório está vazio
    # ou que seu formato não foi reconhecido.
    if not tarifas_por_trecho:
        raise ValueError(
            f"Nenhuma tarifa encontrada em {arquivo_excel.name}."
        )

    # Transforma os valores do dicionário em uma lista.
    resultado = list(tarifas_por_trecho.values())

    # Ordena as tarifas por origem e depois por destino.
    resultado.sort(
        key=lambda item: (
            item["Seção de Origem"].casefold(),
            item["Seção de Destino"].casefold()
        )
    )

    # Retorna o número da linha, as tarifas e os contadores.
    return (
        numero_linha,
        resultado,
        linhas_analisadas,
        linhas_descartadas
    )


# ============================================================
# 7. PROCESSAMENTO DE TODOS OS RELATÓRIOS
# ============================================================

def processar_todos_relatorios():
    """Percorre os Excels da pasta Py e consolida tudo em um JSON."""

    # Localiza todos os arquivos com extensão .xlsx na pasta Py.
    arquivos_excel = sorted(PASTA_RELATORIOS.glob("*.xlsx"))

    # Remove da lista arquivos temporários do Excel.
    # Eles começam com "~$" e aparecem quando uma planilha está aberta.
    arquivos_excel = [
        arquivo
        for arquivo in arquivos_excel
        if not arquivo.name.startswith("~$")
    ]

    # Verifica se encontrou algum Excel.
    if not arquivos_excel:
        raise FileNotFoundError(
            f"Nenhum arquivo .xlsx encontrado em {PASTA_RELATORIOS}"
        )

    # Dicionário principal:
    # cada chave será o número da linha e cada valor será
    # a lista de tarifas daquela linha.
    tarifas_consolidadas = {}

    # Contadores gerais de todos os relatórios.
    total_analisado = 0
    total_descartado = 0

    # Percorre cada Excel encontrado na pasta.
    for arquivo_excel in arquivos_excel:

        # Exibe no terminal qual arquivo está sendo processado.
        print(f"\nProcessando: {arquivo_excel.name}")

        # Processa o relatório atual.
        (
            numero_linha,
            tarifas,
            analisadas,
            descartadas
        ) = processar_relatorio(arquivo_excel)

        # Impede que dois arquivos da mesma linha sejam consolidados
        # sem uma decisão explícita. Isso evita substituir tarifas
        # silenciosamente caso existam relatórios duplicados.
        if numero_linha in tarifas_consolidadas:
            raise ValueError(
                f"Há mais de um relatório para a linha {numero_linha}. "
                f"Mantenha apenas um arquivo Excel dessa linha na pasta Py."
            )

        # Guarda as tarifas agrupadas pelo número da linha.
        tarifas_consolidadas[numero_linha] = tarifas

        # Atualiza os contadores gerais.
        total_analisado += analisadas
        total_descartado += descartadas

        # Mostra quantas tarifas foram encontradas nesse relatório.
        print(f"Linha identificada: {numero_linha}")
        print(f"Tarifas encontradas: {len(tarifas)}")

    # Retorna todos os dados consolidados e os totais.
    return (
        tarifas_consolidadas,
        total_analisado,
        total_descartado
    )


# ============================================================
# 8. FUNÇÃO PRINCIPAL
# ============================================================

def main():
    """Coordena o processamento e a geração do JSON."""

    # Executa o processamento de todos os relatórios.
    try:
        (
            tarifas,
            total_analisado,
            total_descartado
        ) = processar_todos_relatorios()

        # Cria a pasta dados caso ela ainda não exista.
        # parents=True cria pastas intermediárias, se necessário.
        # exist_ok=True evita erro se a pasta já existir.
        PASTA_DADOS.mkdir(
            parents=True,
            exist_ok=True
        )

        # Abre o arquivo JSON para escrita em UTF-8.
        with ARQUIVO_JSON.open(
            "w",
            encoding="utf-8"
        ) as arquivo:

            # Converte o dicionário Python para JSON.
            # ensure_ascii=False preserva acentos.
            # indent=2 deixa o arquivo organizado e legível.
            json.dump(
                tarifas,
                arquivo,
                ensure_ascii=False,
                indent=2
            )

        # Exibe o resumo da execução.
        print("\n====================================")
        print("CONVERSÃO CONCLUÍDA")
        print("====================================")

        # Informa quantos relatórios foram processados.
        print(f"Relatórios processados: {len(tarifas)}")

        # Informa quantas linhas de dados foram analisadas.
        print(f"Registros analisados: {total_analisado}")

        # Informa quantos registros foram descartados.
        print(f"Registros descartados: {total_descartado}")

        # Informa onde o JSON foi salvo.
        print(f"Arquivo gerado: {ARQUIVO_JSON}")

    # Captura erros e apresenta uma mensagem clara.
    except Exception as erro:
        print(f"\nERRO: {erro}", file=sys.stderr)

        # Encerra o programa com código 1 para indicar falha.
        sys.exit(1)


# ============================================================
# 9. INÍCIO DA EXECUÇÃO
# ============================================================

# Executa main() somente quando este arquivo é chamado diretamente.
if __name__ == "__main__":
    main()
