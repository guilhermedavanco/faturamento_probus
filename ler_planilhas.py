import re
import gspread
from pathlib import Path
from google.oauth2.service_account import Credentials


# ============================================================
# CONFIGURAÇÕES GOOGLE SHEETS
# ============================================================

PLANILHA_ID = "1pe2ATHztAhnAnJBSx3qUbCWNaFtMvhK8n_pySKHfeWk"
ABA = "Expedição"

PASTA = Path(__file__).resolve().parent
ARQUIVO_CREDENCIAIS = PASTA / "credenciais-google.json"

ESCOPO = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


# ============================================================
# CONEXÃO COM A PLANILHA
# ============================================================

def conectar_planilha():

    if not ARQUIVO_CREDENCIAIS.exists():
        raise FileNotFoundError(
            f"Arquivo de credenciais não encontrado: "
            f"{ARQUIVO_CREDENCIAIS}"
        )

    credenciais = Credentials.from_service_account_file(
        str(ARQUIVO_CREDENCIAIS),
        scopes=ESCOPO
    )

    cliente = gspread.authorize(credenciais)

    planilha = cliente.open_by_key(PLANILHA_ID)

    return planilha.worksheet(ABA)


# ============================================================
# EXTRAIR CÓDIGO DA TRANSPORTADORA
# ============================================================

def extrair_codigo_transportadora(valor):

    if not valor:
        return None

    resultado = re.search(r"-\s*(\d+)\s*$", str(valor))

    if resultado:
        return resultado.group(1)

    return None


# ============================================================
# BUSCAR SOMENTE PEDIDOS PENDENTES
# ============================================================

def buscar_dados_pedidos_pendentes():

    print("\n====================================")
    print("DIAGNÓSTICO DA LEITURA DA PLANILHA")
    print("====================================")

    print(f"Arquivo executado: {Path(__file__).resolve()}")

    aba = conectar_planilha()

    print(f"Planilha: {aba.spreadsheet.title}")
    print(f"Aba: {aba.title}")

    registros = aba.get("A2:E")

    pedidos = []
    ids_adicionados = set()

    for numero_linha, registro in enumerate(registros, start=2):

        id_pedido = str(
            registro[0] if len(registro) > 0 else ""
        ).strip()

        status = str(
            registro[1] if len(registro) > 1 else ""
        ).strip()

        transportadora = str(
            registro[4] if len(registro) > 4 else ""
        ).strip()

        print(
            f"Linha {numero_linha} | "
            f"ID: {id_pedido!r} | "
            f"Status: {status!r} | "
            f"Transportadora: {transportadora!r}"
        )

        if not id_pedido:
            continue

        if status.casefold() != "pendente":
            print("   -> IGNORADO: não está pendente")
            continue

        if id_pedido in ids_adicionados:
            print("   -> IGNORADO: ID duplicado")
            continue

        codigo = extrair_codigo_transportadora(
            transportadora
        )

        if not codigo:
            print("   -> IGNORADO: transportadora inválida")
            continue

        pedidos.append({
            "pedido": id_pedido,
            "linha": numero_linha,
            "transportadora": transportadora,
            "codigo_transportadora": codigo
        })

        ids_adicionados.add(id_pedido)

        print("   -> ADICIONADO À FILA")

    print("\n====================================")
    print("RESULTADO FINAL")
    print("====================================")

    for pedido in pedidos:
        print(
            f"ID: {pedido['pedido']} | "
            f"Linha: {pedido['linha']} | "
            f"Transportadora: {pedido['codigo_transportadora']}"
        )

    print(f"TOTAL: {len(pedidos)}")

    return pedidos


# ============================================================
# REVALIDAR STATUS ANTES DE ALTERAR
# ============================================================

def revalidar_pedido(pedido, aba=None):

    if aba is None:
        aba = conectar_planilha()

    linha = int(pedido["linha"])

    dados = aba.get(f"A{linha}:B{linha}")

    if not dados:
        print(
            f"Pedido {pedido['pedido']}: "
            f"linha {linha} não encontrada."
        )
        return False

    id_atual = str(
        dados[0][0] if len(dados[0]) > 0 else ""
    ).strip()

    status_atual = str(
        dados[0][1] if len(dados[0]) > 1 else ""
    ).strip()

    if id_atual != str(pedido["pedido"]).strip():
        print(
            f"Pedido {pedido['pedido']} ignorado: "
            f"ID da linha foi alterado para {id_atual!r}."
        )
        return False

    if status_atual.casefold() != "pendente":
        print(
            f"Pedido {pedido['pedido']} ignorado. "
            f"Status atual: {status_atual!r}"
        )
        return False

    return True


# ============================================================
# MARCAR PEDIDOS COMO FATURADOS
# ============================================================

def marcar_pedidos_faturados(pedidos):

    if not pedidos:
        print("Nenhum pedido recebido para atualização.")
        return 0

    print("\n====================================")
    print("ATUALIZANDO PLANILHA")
    print("====================================")

    aba = conectar_planilha()

    print(f"Planilha: {aba.spreadsheet.title}")
    print(f"Aba: {aba.title}")

    # LER OS DADOS PARA VALIDAR AS LINHAS

    dados_planilha = aba.get("A:B")

    atualizacoes = []
    pedidos_por_linha = {}

    for pedido in pedidos:

        try:
            linha = int(pedido["linha"])
            id_pedido = str(pedido["pedido"]).strip()

        except (KeyError, TypeError, ValueError):
            print(
                f"Registro inválido ignorado: {pedido!r}"
            )
            continue

        if linha < 2 or linha > len(dados_planilha):
            print(
                f"Pedido {id_pedido}: linha {linha} inválida."
            )
            continue

        registro = dados_planilha[linha - 1]

        id_atual = str(
            registro[0] if len(registro) > 0 else ""
        ).strip()

        status_atual = str(
            registro[1] if len(registro) > 1 else ""
        ).strip()

        # VALIDAR ID DO PEDIDO

        if id_atual != id_pedido:
            print(
                f"Pedido {id_pedido} NÃO atualizado: "
                f"ID encontrado na linha {linha}: {id_atual!r}"
            )
            continue

        # VALIDAR STATUS ATUAL

        if status_atual.casefold() != "pendente":
            print(
                f"Pedido {id_pedido} NÃO atualizado: "
                f"status atual: {status_atual!r}"
            )
            continue

        # INTERVALO RELATIVO À ABA ATUAL.
        # NÃO INFORMAR O NOME DA ABA NESTE INTERVALO.

        atualizacoes.append({
            "range": f"B{linha}",
            "values": [["Faturado"]]
        })

        pedidos_por_linha[linha] = pedido

        print(
            f"Pedido {id_pedido} validado para atualização."
        )

    if not atualizacoes:
        print("Nenhum pedido passou pela validação.")
        return 0

    # GRAVAR TODOS OS PEDIDOS VALIDADOS EM UMA ÚNICA OPERAÇÃO

    print(
        f"Enviando {len(atualizacoes)} atualizações ao Google Sheets..."
    )

    try:

        resposta = aba.batch_update(atualizacoes)

        print(
            f"Resposta da gravação: {resposta}"
        )

    except Exception as erro:

        print(
            "ERRO AO GRAVAR NA PLANILHA: "
            f"{type(erro).__name__}: {erro}"
        )

        raise

    # ========================================================
    # CONFIRMAR A GRAVAÇÃO COM UMA LEITURA SIMPLES
    # ========================================================

    print("Confirmando os status gravados...")

    # Extrai as linhas dos intervalos B32, B33 etc.
    linhas_atualizadas = []

    for item in atualizacoes:

        correspondencia = re.fullmatch(
            r"B(\d+)",
            item["range"]
        )

        if not correspondencia:
            raise ValueError(
                f"Intervalo inválido na confirmação: "
                f"{item['range']!r}"
            )

        linhas_atualizadas.append(
            int(correspondencia.group(1))
        )

    menor_linha = min(linhas_atualizadas)
    maior_linha = max(linhas_atualizadas)

    # Worksheet.get() recebe somente o intervalo relativo
    # à aba atual. Não usar 'Expedição'!B32 aqui.

    intervalo_confirmacao = (
        f"B{menor_linha}:B{maior_linha}"
    )

    print(
        f"Intervalo utilizado na confirmação: "
        f"{intervalo_confirmacao}"
    )

    try:

        dados_confirmacao = aba.get(
            intervalo_confirmacao
        )

    except Exception as erro:

        print(
            "ERRO AO CONFIRMAR A GRAVAÇÃO: "
            f"{type(erro).__name__}: {erro}"
        )

        raise

    atualizados = 0

    for linha in linhas_atualizadas:

        indice = linha - menor_linha

        registro = (
            dados_confirmacao[indice]
            if indice < len(dados_confirmacao)
            else []
        )

        status_confirmado = str(
            registro[0] if registro else ""
        ).strip()

        pedido_original = pedidos_por_linha[linha]

        id_pedido = str(
            pedido_original["pedido"]
        ).strip()

        if status_confirmado.casefold() == "faturado":

            atualizados += 1

            print(
                f"CONFIRMADO: pedido {id_pedido} "
                "marcado como Faturado."
            )

        else:

            print(
                f"FALHA NA CONFIRMAÇÃO: pedido {id_pedido} | "
                f"Status encontrado: {status_confirmado!r}"
            )

    # ========================================================
    # RESULTADO FINAL
    # ========================================================

    print("\n====================================")
    print("RESULTADO DA ATUALIZAÇÃO")
    print("====================================")

    print(f"Pedidos recebidos: {len(pedidos)}")
    print(f"Pedidos validados: {len(atualizacoes)}")
    print(f"Pedidos confirmados: {atualizados}")

    if atualizados != len(atualizacoes):

        raise Exception(
            "A atualização da planilha não foi confirmada "
            "para todos os pedidos."
        )

    return atualizados


# ============================================================
# MARCAR PEDIDO COMO ERRO
# ============================================================

def marcar_pedido_com_erro(pedido):

    aba = conectar_planilha()

    if not revalidar_pedido(pedido, aba):
        print(
            f"Não foi possível marcar o pedido "
            f"{pedido['pedido']} como ERRO."
        )
        return False

    linha = int(pedido["linha"])

    aba.update_acell(
        f"B{linha}",
        "ERRO"
    )

    # CONFIRMAR ALTERAÇÃO

    dados = aba.get(f"A{linha}:B{linha}")

    if not dados:
        raise Exception(
            f"Não foi possível confirmar o pedido {pedido['pedido']}."
        )

    id_confirmado = str(
        dados[0][0] if len(dados[0]) > 0 else ""
    ).strip()

    status_confirmado = str(
        dados[0][1] if len(dados[0]) > 1 else ""
    ).strip()

    if (
        id_confirmado != str(pedido["pedido"]).strip()
        or status_confirmado.casefold() != "erro"
    ):
        raise Exception(
            f"Falha ao confirmar atualização do pedido {pedido['pedido']}."
        )

    print(
        f"Pedido {pedido['pedido']} "
        "marcado e confirmado como ERRO na planilha."
    )

    return True


# ============================================================
# MARCAR VÁRIOS PEDIDOS COMO ERRO
# ============================================================

def marcar_pedidos_com_erro(pedidos):

    if not pedidos:
        return 0

    atualizados = 0

    for pedido in pedidos:

        try:

            if marcar_pedido_com_erro(pedido):
                atualizados += 1

        except Exception as erro:

            print(
                f"Erro ao marcar pedido "
                f"{pedido.get('pedido')} como ERRO: {erro}"
            )

    return atualizados


# ============================================================
# COMPATIBILIDADE COM CÓDIGO ANTERIOR
# ============================================================

def buscar_pedidos_pendentes():

    pedidos = buscar_dados_pedidos_pendentes()

    return [
        pedido["pedido"]
        for pedido in pedidos
    ]


# ============================================================
# TESTE
# ============================================================

if __name__ == "__main__":

    buscar_dados_pedidos_pendentes()
