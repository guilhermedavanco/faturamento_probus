import time
import pyautogui
import logging
from pathlib import Path
from collections import defaultdict
from pywinauto import Desktop

from ler_planilhas import (
    buscar_dados_pedidos_pendentes,
    marcar_pedidos_faturados
)

# ============================================================
# CONFIGURACOES
# ============================================================

TITULO_PROBUS = "Probus"
TITULO_EMISSAO = ".*Emissão em Lote.*"
TITULO_PARAMETROS = ".*Parâmetros para o Faturamento.*"
TITULO_INFORMACAO = ".*Informação.*"
TITULO_CONSULTA_NFE = ".*Consulta Processamento de NF-e.*"

RESOLUCAO_REFERENCIA = (1600, 900)

TEMPO_ESPERA_CONCLUSAO = 180
TEMPO_ESPERA_CONSULTA = 30

PASTA = Path(__file__).resolve().parent
PASTA.mkdir(parents=True, exist_ok=True)

ARQUIVO_LOG = PASTA / "faturamento.log"

pyautogui.FAILSAFE = True

# ============================================================
# COORDENADAS DE REFERÊNCIA - 1600x900
# ADAPTADAS AUTOMATICAMENTE
# ============================================================

# Janela principal Probus
COORD_FATURAMENTO_CARGA = (410, 148)

# Janela Emissão em Lote
COORD_ID_PEDIDO = (500, 65)
COORD_PESQUISAR = (1542, 295)
COORD_GERAR_DOCTO = (1292, 865)

# Janela Parâmetros para o Faturamento
COORD_USAR_TRANSPORTADOR = (579, 256)
COORD_TRANSPORTADOR = (620, 284)

# Resp Pagto Frete
COORD_RESP_FRETE_1 = (832, 439)
COORD_RESP_FRETE_2 = (832, 530)

# Janela Consulta Processamento NF-e
COORD_FECHAR_CONSULTA = (1542, 842)

# ============================================================
# CONFIGURAR LOG
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    datefmt="%d/%m/%Y %H:%M:%S",
    handlers=[
        logging.FileHandler(ARQUIVO_LOG, encoding="utf-8"),
        logging.StreamHandler()
    ],
    force=True
)

log = logging.getLogger("Faturamento")

# ============================================================
# DIAGNOSTICO DA RESOLUCAO
# ============================================================

def diagnosticar_resolucao():
    """Detecta a resolução atual sem bloquear telas diferentes de 1600x900."""

    largura, altura = pyautogui.size()

    log.info(f"Resolução detectada: {largura}x{altura}")

    log.info(
        "Coordenadas de referência: "
        f"{RESOLUCAO_REFERENCIA[0]}x{RESOLUCAO_REFERENCIA[1]}; "
        "adaptação proporcional ativada."
    )

    return largura, altura


def coordenada_adaptada(coordenada, janela=None):
    """Adapta coordenadas da tela-base 1600x900 para a tela atual.

    Quando a janela informada está maximizada (ou ocupa quase toda a tela),
    usa o retângulo real dela. Para diálogos menores, usa a escala do desktop.
    """

    largura_atual, altura_atual = pyautogui.size()

    largura_base, altura_base = RESOLUCAO_REFERENCIA

    if janela is not None:
        try:
            ret = janela.rectangle()

            largura_janela = ret.right - ret.left
            altura_janela = ret.bottom - ret.top

            if (
                largura_janela >= largura_atual * 0.85
                and altura_janela >= altura_atual * 0.75
            ):
                x = ret.left + round(
                    coordenada[0] * largura_janela / largura_base
                )

                y = ret.top + round(
                    coordenada[1] * altura_janela / altura_base
                )

                return (
                    max(0, min(x, largura_atual - 1)),
                    max(0, min(y, altura_atual - 1)),
                )

        except Exception as erro:
            log.debug(
                f"Não foi possível usar o retângulo da janela: {erro}"
            )

    x = round(coordenada[0] * largura_atual / largura_base)
    y = round(coordenada[1] * altura_atual / altura_base)

    x = max(0, min(x, largura_atual - 1))
    y = max(0, min(y, altura_atual - 1))

    return x, y


def clicar_adaptado(
    coordenada,
    duplo=False,
    descricao="elemento",
    janela=None,
):
    """Executa clique usando a posição adaptada à janela/tela atual."""

    x, y = coordenada_adaptada(
        coordenada,
        janela=janela
    )

    log.info(
        f"Clique adaptado em {descricao}: "
        f"base={coordenada}, atual=({x}, {y})"
    )

    if duplo:
        pyautogui.doubleClick(
            x=x,
            y=y,
            interval=0.15
        )
    else:
        pyautogui.click(
            x=x,
            y=y
        )

    return x, y


# ============================================================
# LOCALIZAR BOTÃO PELO TEXTO
# ============================================================

def localizar_botao(janela, nome_botao):

    nome_procurado = nome_botao.casefold()

    for controle in janela.descendants():
        try:
            texto = controle.window_text().strip()
            texto = texto.replace("&", "").strip().casefold()

            if (
                texto == nome_procurado
                and controle.is_visible()
                and controle.is_enabled()
            ):
                return controle

        except Exception:
            continue

    return None


# ============================================================
# POSICIONAR MOUSE E CLICAR EM UM BOTÃO
# ============================================================

def posicionar_e_clicar(janela, nome_botao):

    log.info(f"Localizando botão: {nome_botao}")

    janela.set_focus()

    time.sleep(1)

    botao = localizar_botao(
        janela,
        nome_botao
    )

    if botao is None:
        raise Exception(
            f"Botão '{nome_botao}' não encontrado ou desabilitado."
        )

    retangulo = botao.rectangle()

    centro_x = (
        retangulo.left + retangulo.right
    ) // 2

    centro_y = (
        retangulo.top + retangulo.bottom
    ) // 2

    log.info(
        f"Botão {nome_botao} localizado: "
        f"X={centro_x}, Y={centro_y}"
    )

    pyautogui.moveTo(
        centro_x,
        centro_y,
        duration=0.5
    )

    time.sleep(0.5)

    botao.click_input()

    log.info(f"Clique em {nome_botao} executado.")

    return True


# ============================================================
# PREENCHER TRANSPORTADORA
# ============================================================

def preencher_transportadora(codigo, parametros):

    codigo = str(codigo).strip()

    if not codigo.isdigit():
        raise ValueError(
            f"Código de transportadora inválido: {codigo}"
        )

    log.info(
        f"Iniciando preenchimento da transportadora: {codigo}"
    )

    parametros.set_focus()

    time.sleep(1)

    # DESMARCAR USAR TRANSPORTADOR DO PEDIDO

    log.info(
        "Desmarcando Usar Transportador do Pedido..."
    )

    clicar_adaptado(
        COORD_USAR_TRANSPORTADOR,
        descricao="Usar Transportador do Pedido"
    )

    time.sleep(0.5)

    # PREENCHER TRANSPORTADOR

    log.info(
        f"Preenchendo Transportador: {codigo}"
    )

    clicar_adaptado(
        COORD_TRANSPORTADOR,
        descricao="campo Transportador"
    )

    pyautogui.hotkey("ctrl", "a")

    pyautogui.write(
        codigo,
        interval=0.05
    )

    time.sleep(1)

    # PRIMEIRO RESP PAGTO FRETE

    log.info(
        "Selecionando primeira opção do primeiro Resp Pagto Frete..."
    )

    clicar_adaptado(
        COORD_RESP_FRETE_1,
        descricao="primeiro Resp. Pagto Frete"
    )

    time.sleep(0.5)

    pyautogui.press("home")
    pyautogui.press("enter")

    time.sleep(0.5)

    # SEGUNDO RESP PAGTO FRETE

    log.info(
        "Selecionando primeira opção do segundo Resp Pagto Frete..."
    )

    clicar_adaptado(
        COORD_RESP_FRETE_2,
        descricao="segundo Resp. Pagto Frete"
    )

    time.sleep(0.5)

    pyautogui.press("home")
    pyautogui.press("enter")

    time.sleep(1)

    log.info(
        "Transportadora e Resp Pagto Frete preenchidos."
    )

    # CLICAR EM OK DOS PARAMETROS

    posicionar_e_clicar(
        parametros,
        "OK"
    )

    log.info(
        "Parâmetros enviados ao Probus."
    )


# ============================================================
# AGUARDAR CONCLUSAO DO PROBUS E CLICAR EM OK
# ============================================================

def aguardar_conclusao_probus(
    timeout=TEMPO_ESPERA_CONCLUSAO
):

    log.info(
        "Aguardando confirmação final do faturamento..."
    )

    desktop = Desktop(backend="win32")

    inicio = time.monotonic()

    while time.monotonic() - inicio < timeout:

        janelas = desktop.windows(
            title_re=TITULO_INFORMACAO,
            visible_only=True
        )

        for janela_info in janelas:
            try:
                textos = []

                for controle in janela_info.descendants():
                    try:
                        texto = controle.window_text().strip()

                        if texto:
                            textos.append(texto)

                    except Exception:
                        continue

                mensagem = " ".join(textos).casefold()

                if "faturamento concluído!" not in mensagem:
                    continue

                log.info(
                    "Mensagem de faturamento concluído localizada."
                )

                janela_info.set_focus()

                time.sleep(0.5)

                botao_ok = localizar_botao(
                    janela_info,
                    "OK"
                )

                if botao_ok is None:
                    raise Exception(
                        "Botão OK da confirmação final não encontrado."
                    )

                botao_ok.click_input()

                log.info(
                    "OK da confirmação final clicado."
                )

                time.sleep(1)

                return True

            except Exception:
                log.exception(
                    "Erro ao processar janela de confirmação."
                )

                raise

        time.sleep(1)

    raise TimeoutError(
        "O Probus não apresentou a mensagem "
        "'Faturamento concluído!' dentro de "
        f"{timeout} segundos."
    )


# ============================================================
# FECHAR CONSULTA PROCESSAMENTO DE NF-e
# ============================================================

def fechar_consulta_nfe(
    timeout=TEMPO_ESPERA_CONSULTA
):

    log.info(
        "Aguardando janela Consulta Processamento de NF-e..."
    )

    desktop = Desktop(backend="win32")

    consulta = desktop.window(
        title_re=TITULO_CONSULTA_NFE
    )

    try:
        consulta.wait(
            "exists visible",
            timeout=timeout
        )

        consulta.set_focus()

        time.sleep(1)

        log.info(
            "Janela Consulta Processamento de NF-e localizada."
        )

        # PRIORIDADE: CLICAR NO BOTÃO REAL "FECHAR"

        log.info(
            "Localizando botão Fechar da Consulta NF-e..."
        )

        botao_fechar = localizar_botao(
            consulta,
            "Fechar"
        )

        if botao_fechar is not None:

            botao_fechar.click_input()

            log.info(
                "Botão Fechar acionado pelo Pywinauto."
            )

        else:

            log.warning(
                "Botão Fechar não foi exposto como controle; "
                "usando coordenada adaptada."
            )

            clicar_adaptado(
                COORD_FECHAR_CONSULTA,
                descricao="botão Fechar da Consulta NF-e",
                janela=consulta
            )

        # AGUARDAR A JANELA FECHAR

        inicio = time.monotonic()

        while time.monotonic() - inicio < 10:

            try:
                if not consulta.is_visible():
                    log.info(
                        "Consulta Processamento de NF-e fechada com sucesso."
                    )

                    return True

            except Exception:
                log.info(
                    "Consulta Processamento de NF-e fechada."
                )

                return True

            time.sleep(0.5)

        raise TimeoutError(
            "O botão Fechar foi acionado, mas a janela "
            "Consulta Processamento de NF-e continua aberta."
        )

    except Exception as erro:
        raise Exception(
            f"Não foi possível fechar a consulta de NF-e: {erro}"
        )


# ============================================================
# VALIDAR IDS ANTES DE INICIAR O PROBUS
# ============================================================

def normalizar_id_pedido(valor):
    """Retorna o ID numérico do pedido ou None quando for inválido."""

    if valor is None or isinstance(valor, bool):
        return None

    if isinstance(valor, int):
        return str(valor) if valor > 0 else None

    if isinstance(valor, float):
        if valor.is_integer() and valor > 0:
            return str(int(valor))

        return None

    texto = str(valor).strip()

    if texto.isdigit() and int(texto) > 0:
        return texto

    # Algumas planilhas podem entregar números inteiros como texto "12345.0".

    if texto.endswith('.0') and texto[:-2].isdigit() and int(texto[:-2]) > 0:
        return texto[:-2]

    return None


def filtrar_pedidos_com_id_valido(pedidos):
    """Mantém somente registros com ID de pedido numérico e não vazio."""

    validos = []
    invalidos = 0

    for pedido in pedidos or []:

        if not isinstance(pedido, dict):
            invalidos += 1

            log.warning("Registro ignorado: formato de pedido inválido.")

            continue

        pedido_id = normalizar_id_pedido(pedido.get("pedido"))

        if pedido_id is None:
            invalidos += 1

            log.warning(
                "Pedido ignorado por ID vazio ou inválido: %s",
                pedido.get("pedido")
            )

            continue

        pedido["pedido"] = pedido_id

        validos.append(pedido)

    if invalidos:
        log.warning(
            "Total de registros ignorados por ID inválido: %s",
            invalidos
        )

    return validos


# ============================================================
# AGRUPAR PEDIDOS POR TRANSPORTADORA
# ============================================================

def agrupar_pedidos_por_transportadora(pedidos):

    grupos = defaultdict(list)

    for pedido in pedidos:

        codigo = str(
            pedido["codigo_transportadora"]
        ).strip()

        if not codigo.isdigit():
            log.error(
                f"Pedido {pedido['pedido']} possui código inválido."
            )

            continue

        grupos[codigo].append(pedido)

    return grupos


# ============================================================
# PESQUISAR PEDIDOS
# ============================================================

def pesquisar_pedidos(janela, pedidos):

    ids = [
        str(pedido["pedido"]).strip()
        for pedido in pedidos
    ]

    texto_pedidos = ",".join(ids)

    log.info(
        f"IDs enviados ao Probus: {texto_pedidos}"
    )

    janela.set_focus()

    time.sleep(0.5)

    clicar_adaptado(
        COORD_ID_PEDIDO,
        descricao="campo ID Pedido",
        janela=janela
    )

    time.sleep(0.5)

    pyautogui.hotkey("ctrl", "a")

    pyautogui.write(
        texto_pedidos,
        interval=0.02
    )

    time.sleep(1)

    log.info("Executando pesquisa...")

    clicar_adaptado(
        COORD_PESQUISAR,
        descricao="botão Pesquisar",
        janela=janela
    )

    time.sleep(3)

    log.info("Pesquisa executada.")


# ============================================================
# GERAR DOCUMENTOS
# ============================================================

def clicar_gerar_documentos(janela):

    log.info(
        "Localizando botão Gerar Docto(s)..."
    )

    janela.set_focus()

    time.sleep(1)

    botao = None

    for controle in janela.descendants():
        try:
            texto = (
                controle.window_text()
                .strip()
                .casefold()
            )

            if (
                "gerar docto" in texto
                and controle.is_visible()
                and controle.is_enabled()
            ):
                botao = controle

                break

        except Exception:
            continue

    if botao:

        retangulo = botao.rectangle()

        centro_x = (
            retangulo.left + retangulo.right
        ) // 2

        centro_y = (
            retangulo.top + retangulo.bottom
        ) // 2

        pyautogui.moveTo(
            centro_x,
            centro_y,
            duration=0.5
        )

        time.sleep(0.5)

        botao.click_input()

        log.info(
            "Gerar Docto(s) acionado pelo Pywinauto."
        )

    else:

        log.warning(
            "Botão não encontrado pelo texto. "
            "Utilizando coordenadas."
        )

        janela.set_focus()

        clicar_adaptado(
            COORD_GERAR_DOCTO,
            descricao="botão Gerar Docto(s)",
            janela=janela
        )

    # AGUARDAR JANELA DE PARAMETROS

    log.info(
        "Aguardando janela de parâmetros..."
    )

    desktop = Desktop(backend="win32")

    parametros = desktop.window(
        title_re=TITULO_PARAMETROS
    )

    try:
        parametros.wait(
            "exists visible",
            timeout=10
        )

        parametros.set_focus()

        time.sleep(1)

        log.info(
            "Janela de parâmetros localizada."
        )

        return parametros

    except Exception:
        raise Exception(
            "O Probus não abriu a janela "
            "Parâmetros para o Faturamento."
        )


# ============================================================
# PROCESSAR TRANSPORTADORA
# ============================================================


# ============================================================
# PROCESSAR TRANSPORTADORA
# ============================================================

def processar_transportadora(janela, codigo, pedidos):

    transportadora = pedidos[0]["transportadora"]

    log.info("=" * 60)
    log.info(f"TRANSPORTADORA: {transportadora}")
    log.info(f"CÓDIGO: {codigo}")
    log.info(f"TOTAL DE PEDIDOS: {len(pedidos)}")

    for pedido in pedidos:
        log.info(
            f"Pedido: {pedido['pedido']} | "
            f"Linha: {pedido['linha']}"
        )

    # PESQUISAR SOMENTE OS PEDIDOS DESTA TRANSPORTADORA

    pesquisar_pedidos(janela, pedidos)

    # GERAR DOCUMENTOS

    parametros = clicar_gerar_documentos(janela)

    # PREENCHER TRANSPORTADORA E CONFIRMAR OS PARÂMETROS

    preencher_transportadora(codigo, parametros)

    # AGUARDAR "FATURAMENTO CONCLUÍDO!" E CLICAR EM OK

    aguardar_conclusao_probus()

    log.info(
        "Confirmação final do Probus recebida."
    )

    # FECHAR CONSULTA DE NF-e ANTES DE ATUALIZAR A PLANILHA

    fechar_consulta_nfe()

    log.info(
        "Consulta Processamento de NF-e fechada com sucesso."
    )

    # ATUALIZAR SOMENTE OS PEDIDOS DESTA TRANSPORTADORA

    log.info(
        "Iniciando atualização da planilha..."
    )

    quantidade_atualizada = marcar_pedidos_faturados(pedidos)

    log.info(
        "Atualização da planilha finalizada. "
        "Transportadora: %s | "
        "Pedidos do lote: %s | "
        "Pedidos atualizados: %s",
        transportadora,
        len(pedidos),
        quantidade_atualizada
    )

    log.info(
        f"Transportadora {transportadora} finalizada."
    )

    return True


    transportadora = pedidos[0]["transportadora"]

    log.info("=" * 60)
    log.info(f"TRANSPORTADORA: {transportadora}")
    log.info(f"CÓDIGO: {codigo}")
    log.info(f"TOTAL DE PEDIDOS: {len(pedidos)}")

    for pedido in pedidos:
        log.info(
            f"Pedido: {pedido['pedido']} | "
            f"Linha: {pedido['linha']}"
        )

    # PESQUISAR SOMENTE OS PEDIDOS DESTA TRANSPORTADORA

    pesquisar_pedidos(janela, pedidos)

    # GERAR DOCUMENTOS

    parametros = clicar_gerar_documentos(janela)

    # PREENCHER TRANSPORTADORA E CONFIRMAR OS PARÂMETROS

    preencher_transportadora(codigo, parametros)

    # AGUARDAR "FATURAMENTO CONCLUÍDO!" E CLICAR EM OK

    aguardar_conclusao_probus()

    # ATUALIZAR IMEDIATAMENTE APÓS O OK,
    # SOMENTE OS PEDIDOS DESTA TRANSPORTADORA

    log.info(
        "Confirmação final do Probus recebida. "
        "Atualizando somente os pedidos desta transportadora..."
    )

    marcar_pedidos_faturados(pedidos)

    log.info(
        f"Planilha atualizada: {len(pedidos)} pedidos da "
        f"transportadora {transportadora} marcados como Faturado."
    )

    # DEPOIS DA ATUALIZAÇÃO, FECHAR A CONSULTA DE NF-e

    fechar_consulta_nfe()

    log.info(
        f"Transportadora {transportadora} finalizada."
    )

    return True


# ============================================================
# INICIAR AUTOMACAO
# ============================================================

def iniciar_automacao():

    log.info("=" * 60)

    log.info("INICIANDO AUTOMACAO DO FATURAMENTO")

    try:

        # ====================================================
        # LER E VALIDAR PLANILHA ANTES DE INTERAGIR COM PROBUS
        # ====================================================

        log.info("Consultando pedidos pendentes na planilha...")

        pedidos = buscar_dados_pedidos_pendentes()

        if not pedidos:
            log.warning(
                "Nenhum pedido pendente foi retornado pela planilha. "
                "Automação cancelada antes de abrir o faturamento."
            )

            return

        # VALIDAR OS IDS

        pedidos = filtrar_pedidos_com_id_valido(pedidos)

        if not pedidos:
            log.warning(
                "Nenhum ID de pedido válido foi localizado. "
                "Automação cancelada imediatamente; nenhuma ação foi "
                "executada no Probus."
            )

            return

        log.info(
            "Total de pedidos com ID válido: %s",
            len(pedidos)
        )

        # ====================================================
        # AGRUPAR PEDIDOS POR TRANSPORTADORA
        # ====================================================

        grupos = agrupar_pedidos_por_transportadora(pedidos)

        if not grupos:
            log.warning(
                "Existem IDs válidos, mas nenhum pedido possui código de "
                "transportadora válido. Automação cancelada antes de abrir o Probus."
            )

            return

        # SELECIONAR PRIMEIRA TRANSPORTADORA NA ORDEM DA PLANILHA

        codigo, pedidos_selecionados = next(iter(grupos.items()))

        transportadora = pedidos_selecionados[0]["transportadora"]

        # ====================================================
        # SOMENTE AGORA INICIA A INTERAÇÃO COM O PROBUS
        # ====================================================

        diagnosticar_resolucao()

        desktop = Desktop(backend="win32")

        log.info("Procurando Probus...")

        probus = desktop.window(
            title=TITULO_PROBUS,
            class_name="TFMenuP"
        )

        if not probus.exists():
            raise Exception("Probus não encontrado!")

        probus.maximize()

        probus.set_focus()

        time.sleep(2)

        # ABRIR FATURAMENTO P/ CARGA

        log.info("Abrindo Faturamento p/ Carga...")

        clicar_adaptado(
            COORD_FATURAMENTO_CARGA,
            duplo=True,
            descricao="atalho Faturamento p/ Carga",
            janela=probus
        )

        time.sleep(1)

        # LOCALIZAR EMISSÃO EM LOTE

        janela = desktop.window(title_re=TITULO_EMISSAO)

        if not janela.exists():
            raise Exception("Janela de Emissão em Lote não encontrada.")

        janela.maximize()

        janela.set_focus()

        time.sleep(2)

        log.info("Janela de Emissão em Lote localizada.")

        log.info("=" * 60)

        log.info(
            "Transportadora selecionada: %s",
            transportadora
        )

        log.info(
            "Código: %s",
            codigo
        )

        log.info(
            "Pedidos selecionados: %s",
            len(pedidos_selecionados)
        )

        log.info(
            "Outras transportadoras aguardando: %s",
            len(grupos) - 1
        )

        # PROCESSAR PRIMEIRA TRANSPORTADORA

        resultado = processar_transportadora(
            janela,
            codigo,
            pedidos_selecionados
        )

        if not resultado:
            log.warning("Execução interrompida.")

            return

        log.info("=" * 60)

        log.info(
            "EXECUÇÃO CONCLUÍDA: %s",
            transportadora
        )

        log.info(
            "As demais transportadoras permanecem pendentes."
        )

    except Exception as erro:
        log.exception(
            "ERRO NA AUTOMACAO: %s",
            erro
        )

    finally:
        log.info("FIM DA EXECUCAO")
        log.info("=" * 60)


# ============================================================
# EXECUCAO
# ============================================================

if __name__ == "__main__":
    iniciar_automacao()