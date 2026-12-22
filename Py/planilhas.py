
"""
Lê o relatório de tarifas exportado pelo sistema e gera um arquivo JSON
contendo somente três informações:
- Seção de Origem
- Seção de Destino
- Valor

O objetivo é preparar os dados para que o JavaScript do site da Rodotur
consiga ler e montar automaticamente as tabelas de tarifas.
"""

# Importa a biblioteca argparse.
# Ela permite receber informações pelo terminal, como o nome do Excel.
import argparse

# Importa a biblioteca json.
# Será utilizada para transformar os dados Python em um arquivo JSON.
import json

# Importa a biblioteca re (expressões regulares).
# OBSERVAÇÃO: não está sendo utilizada atualmente no código.
import re

# Importa a biblioteca sys.
# Será utilizada para exibir erros no terminal e encerrar o programa.
import sys

# Decimal permite trabalhar com números decimais com maior precisão.
# InvalidOperation permite identificar erros na conversão de valores.
from decimal import Decimal, InvalidOperation

# Path facilita trabalhar com caminhos e nomes de arquivos.
# Permite verificar se o Excel existe e definir onde salvar o JSON.
from pathlib import Path

# Importa a função load_workbook da biblioteca openpyxl.
# Ela permite abrir e ler arquivos Excel (.xlsx e .xlsm).
from openpyxl import load_workbook


# ============================================================
# 1. NORMALIZAÇÃO DOS TEXTOS
# ============================================================

def normalizar_texto(valor):

    # Verifica se a célula do Excel está vazia.
    if valor is None:

        # Se estiver vazia, retorna um texto vazio.
        return ""

    # Converte o conteúdo para texto com str().
    # strip() remove espaços no início e no final.
    # split() separa o texto pelos espaços, inclusive espaços repetidos.
    # join() reúne novamente as partes usando apenas um espaço.
    #
    # Exemplo:
    # "  Goiana    x    Recife  " vira "Goiana x Recife".
    return " ".join(str(valor).strip().split())


# ============================================================
# 2. LOCALIZAÇÃO DO CABEÇALHO DO EXCEL
# ============================================================

def localizar_cabecalho(ws):

    # Percorre todas as linhas da planilha.
    # iter_rows() lê as linhas.
    # values_only=True retorna somente os valores das células.
    # enumerate() adiciona um contador para identificar a linha.
    # start=1 faz a contagem começar na linha 1 do Excel.
    for numero_linha, linha in enumerate(
        ws.iter_rows(values_only=True), start=1
    ):

        # Normaliza os valores de cada célula.
        # casefold() converte o texto para minúsculas,
        # facilitando a comparação sem diferenciar maiúsculas.
        valores = [
            normalizar_texto(v).casefold()
            for v in linha
        ]

        # Verifica se a linha possui os títulos "Valor" e "Tarifa".
        # Isso ajuda a identificar a linha do cabeçalho do relatório.
        if "valor" in valores and "tarifa" in valores:

            # Tenta localizar as colunas necessárias.
            try:

                # Localiza "Seção de Origem".
                # O +1 indica que a informação da origem está
                # na coluna seguinte ao título mesclado.
                origem_idx = valores.index("seção de origem") + 1

                # Localiza "Seção de Destino".
                # O +1 indica a coluna seguinte ao título mesclado.
                destino_idx = valores.index("seção de destino") + 1

                # Localiza diretamente a coluna "Valor".
                valor_idx = valores.index("valor")

                # Retorna:
                # 1. Número da linha do cabeçalho.
                # 2. Índice da coluna de origem.
                # 3. Índice da coluna de destino.
                # 4. Índice da coluna de valor.
                #
                # Os índices começam em zero, diferentemente
                # da numeração das linhas do Excel.
                return numero_linha, origem_idx, destino_idx, valor_idx

            # Se algum título não for encontrado, continua
            # procurando em outras linhas da planilha.
            except ValueError:
                continue

    # Se terminar de percorrer a planilha sem encontrar
    # os cabeçalhos necessários, gera um erro.
    raise ValueError(
        "Não encontrei os cabeçalhos 'Seção de Origem', "
        "'Seção de Destino' e 'Valor' na planilha."
    )


# ============================================================
# 3. CONVERSÃO DOS VALORES DAS TARIFAS
# ============================================================

def converter_valor(valor):

    # Verifica se o valor está vazio.
    if valor is None or str(valor).strip() == "":

        # Se estiver vazio, informa que o valor é inválido.
        raise ValueError("valor vazio")

    # Verifica se o Excel já entregou um número.
    # Nesse caso, não precisamos interpretar texto.
    if isinstance(valor, (int, float, Decimal)):

        # Converte o número para float.
        return float(valor)

    # Converte o conteúdo para texto.
    # strip() remove espaços externos.
    # replace() remove o símbolo R$ e espaços internos.
    #
    # Exemplo:
    # "R$ 1.234,56" vira "1.234,56".
    texto = str(valor).strip().replace("R$", "").replace(" ", "")

    # Verifica se existe vírgula no valor.
    # Se existir, considera o formato brasileiro.
    if "," in texto:

        # Remove pontos de milhar e troca a vírgula decimal por ponto.
        #
        # Exemplo:
        # "1.234,56" vira "1234.56".
        texto = texto.replace(".", "").replace(",", ".")

    # Tenta converter o texto para Decimal.
    try:
        numero = Decimal(texto)

    # Se a conversão falhar, captura o erro.
    except InvalidOperation as exc:

        # Informa qual valor não pôde ser convertido.
        raise ValueError(f"valor inválido: {valor!r}") from exc

    # Retorna o número convertido para float.
    return float(numero)


# ============================================================
# 4. LEITURA E TRATAMENTO DA PLANILHA
# ============================================================

def processar_planilha(arquivo):

    # Abre o arquivo Excel.
    #
    # data_only=True:
    # Se uma célula possuir fórmula, tenta retornar o resultado
    # calculado e armazenado pelo Excel.
    #
    # read_only=True:
    # Otimiza a leitura de arquivos grandes, evitando carregar
    # toda a estrutura editável da planilha na memória.
    workbook = load_workbook(
        arquivo,
        data_only=True,
        read_only=True
    )

    # Cria um dicionário vazio para armazenar as tarifas.
    #
    # A chave será a combinação de origem e destino.
    # Isso permite identificar trechos duplicados.
    registros_por_trecho = {}

    # Contador de linhas válidas que chegaram à etapa de conversão.
    total_linhas = 0

    # Contador de registros que apresentaram valor inválido.
    descartadas = 0

    # Percorre todas as abas existentes no arquivo Excel.
    for ws in workbook.worksheets:

        # Tenta localizar os cabeçalhos na aba atual.
        try:
            linha_cabecalho, origem_idx, destino_idx, valor_idx = (
                localizar_cabecalho(ws)
            )

        # Se a aba não possuir os cabeçalhos esperados,
        # ignora essa aba e passa para a próxima.
        except ValueError:
            continue

        # Percorre as linhas abaixo do cabeçalho.
        # min_row começa a leitura na linha seguinte ao cabeçalho.
        # values_only retorna apenas os valores das células.
        for linha in ws.iter_rows(
            min_row=linha_cabecalho + 1,
            values_only=True
        ):

            # Obtém a origem usando o índice identificado anteriormente.
            #
            # A condição evita acessar uma posição inexistente.
            # Se não houver coluna, retorna None e normalizar_texto
            # transforma isso em texto vazio.
            origem = normalizar_texto(
                linha[origem_idx]
                if origem_idx < len(linha)
                else None
            )

            # Obtém e normaliza a seção de destino.
            destino = normalizar_texto(
                linha[destino_idx]
                if destino_idx < len(linha)
                else None
            )

            # Obtém o valor original da tarifa.
            # A conversão numérica será feita posteriormente.
            valor_bruto = (
                linha[valor_idx]
                if valor_idx < len(linha)
                else None
            )

            # Ignora linhas que não tenham origem, destino ou valor.
            #
            # Isso evita importar:
            # - Linhas vazias.
            # - Rodapés do relatório.
            # - Registros incompletos.
            if not origem or not destino or valor_bruto is None:
                continue

            # Incrementa o contador de linhas que serão analisadas.
            total_linhas += 1

            # Tenta converter o valor da tarifa para número.
            try:
                valor = converter_valor(valor_bruto)

            # Se o valor for inválido, contabiliza e ignora a linha.
            except ValueError:
                descartadas += 1
                continue

            # Cria uma chave única para identificar o trecho.
            #
            # casefold() evita tratar "Goiana" e "GOIANA"
            # como origens diferentes.
            #
            # Exemplo:
            # ("goiana", "recife")
            chave = (
                origem.casefold(),
                destino.casefold()
            )

            # Armazena os dados no dicionário.
            #
            # Se a mesma combinação de origem e destino aparecer
            # novamente, o registro anterior será substituído.
            #
            # ATENÇÃO:
            # Isso mantém a última ocorrência encontrada na planilha,
            # e não necessariamente a tarifa mais recente por data.
            registros_por_trecho[chave] = {
                "Seção de Origem": origem,
                "Seção de Destino": destino,
                "Valor": valor
            }

    # Fecha o arquivo Excel após terminar a leitura.
    workbook.close()

    # Verifica se alguma tarifa foi encontrada.
    if not registros_por_trecho:

        # Se o dicionário estiver vazio, informa que não encontrou dados.
        raise ValueError(
            "Nenhuma tarifa foi encontrada. Confira se o arquivo segue "
            "o modelo de relatório exportado pelo sistema."
        )

    # Transforma os valores do dicionário em uma lista.
    #
    # O JSON será gerado a partir dessa lista.
    resultado = list(registros_por_trecho.values())

    # Ordena as tarifas alfabeticamente.
    #
    # Primeiro pela origem e depois pelo destino.
    resultado.sort(
        key=lambda item: (
            item["Seção de Origem"].casefold(),
            item["Seção de Destino"].casefold()
        )
    )

    # Retorna três informações para a função principal:
    # 1. Lista final de tarifas.
    # 2. Quantidade de linhas analisadas.
    # 3. Quantidade de linhas descartadas por valor inválido.
    return resultado, total_linhas, descartadas


# ============================================================
# 5. FUNÇÃO PRINCIPAL DO PROGRAMA
# ============================================================

def main():

    # Cria o interpretador dos argumentos recebidos pelo terminal.
    parser = argparse.ArgumentParser(
        description="Converte o relatório Excel de tarifas para JSON."
    )

    # Define o primeiro argumento obrigatório:
    # o caminho do arquivo Excel.
    #
    # Exemplo:
    # py planilhas.py Relatorio.xlsx
    parser.add_argument(
        "arquivo_excel",
        help="Caminho do arquivo .xlsx ou .xlsm"
    )

    # Define o segundo argumento como opcional:
    # o nome do arquivo JSON que será gerado.
    parser.add_argument(
        "arquivo_json",
        nargs="?",
        help="Nome/caminho do JSON de saída (padrão: tarifas.json)"
    )

    # Lê os argumentos digitados pelo usuário no terminal.
    args = parser.parse_args()

    # Transforma o nome do Excel em um objeto Path.
    entrada = Path(args.arquivo_excel)

    # Define o caminho do JSON.
    #
    # Se o usuário informar um segundo argumento, utiliza esse nome.
    # Caso contrário, cria tarifas.json na mesma pasta do Excel.
    saida = (
        Path(args.arquivo_json)
        if args.arquivo_json
        else entrada.with_name("tarifas.json")
    )

    # Verifica se o arquivo Excel realmente existe.
    if not entrada.exists():

        # Exibe a mensagem de erro na saída de erros do terminal.
        print(
            f"ERRO: arquivo não encontrado: {entrada}",
            file=sys.stderr
        )

        # Encerra o programa com código 1, indicando falha.
        sys.exit(1)

    # Inicia o tratamento dentro de um bloco de proteção.
    # Assim, erros inesperados podem ser apresentados no terminal.
    try:

        # Chama a função que lê e trata a planilha.
        #
        # Recebe:
        # - tarifas: lista de registros tratados.
        # - total: quantidade de linhas analisadas.
        # - descartadas: quantidade de registros inválidos.
        tarifas, total, descartadas = processar_planilha(entrada)

        # Cria a pasta de destino, caso ela ainda não exista.
        # parents=True permite criar pastas intermediárias.
        # exist_ok=True evita erro se a pasta já existir.
        saida.parent.mkdir(
            parents=True,
            exist_ok=True
        )

        # Abre o arquivo JSON para escrita.
        # encoding="utf-8" preserva caracteres como ç e ã.
        with saida.open(
            "w",
            encoding="utf-8"
        ) as arquivo:

            # Converte a lista Python para o formato JSON.
            #
            # ensure_ascii=False:
            # Preserva acentos e caracteres especiais.
            #
            # indent=2:
            # Organiza o JSON com identação de dois espaços,
            # facilitando a leitura humana.
            json.dump(
                tarifas,
                arquivo,
                ensure_ascii=False,
                indent=2
            )

        # Exibe uma mensagem de sucesso.
        print("Conversão concluída.")

        # Informa o arquivo Excel utilizado.
        print(f"Arquivo de entrada: {entrada}")

        # Informa onde o JSON foi salvo.
        print(f"Arquivo JSON:       {saida}")

        # Informa quantas tarifas únicas foram geradas.
        print(f"Tarifas no JSON:    {len(tarifas)}")

        # Informa quantas linhas chegaram à conversão.
        print(f"Linhas analisadas:  {total}")

        # Informa quantos registros foram descartados.
        print(f"Linhas descartadas: {descartadas}")

    # Captura qualquer exceção ocorrida durante o processamento.
    except Exception as erro:

        # Exibe a descrição do erro no terminal.
        print(
            f"ERRO: {erro}",
            file=sys.stderr
        )

        # Encerra o programa indicando falha.
        sys.exit(1)


# ============================================================
# 6. PONTO DE ENTRADA DO PROGRAMA
# ============================================================

# Verifica se este arquivo Python está sendo executado diretamente.
#
# Se estiver sendo executado como script, chama main().
#
# Se for importado por outro arquivo Python,
# main() não será executada automaticamente.
if __name__ == "__main__":
    main()
