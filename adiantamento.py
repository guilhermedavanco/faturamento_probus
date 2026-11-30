# -*- coding: utf-8 -*-
"""
Tratamento da janela "Seleção de Adiantamento" do Probus.

REGRAS DE SEGURANÇA
1. A data do adiantamento deve ser igual à emissão da nota ou estar
   até 10 dias antes dela (inclusive).
2. "Val. Receb." deve ser exatamente igual ao "Valor do Documento".
3. Nunca somar adiantamentos.
4. Sem correspondência segura, clicar em "Fechar".
5. Se a janela não aparecer, não interfere no faturamento.
6. Havendo mais de um elegível, utilizar o de data mais recente.
7. Se o OCR falhar ou for incompleto, não utilizar adiantamento.

Integração:
    tratar_tela_adiantamento(data_emissao=data_real_da_nota)

IMPORTANTE: passe a data real de emissão da nota. Se omitida, o módulo
usa a data atual do Windows como alternativa.

CALIBRAÇÃO
As coordenadas abaixo estão em pixels da janela, tomando como referência
a janela de 753 x 449 (escalonada automaticamente se o tamanho mudar).
Foram medidas sobre uma captura real da tela de adiantamento.
"""

import ctypes
import logging
import re
import time
from ctypes import wintypes
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pyautogui
from pywinauto import Desktop

try:
    import pytesseract
    from PIL import Image, ImageEnhance, ImageOps
except ImportError:
    pytesseract = None
    Image = None
    ImageEnhance = None
    ImageOps = None


# ============================================================
# CONFIGURAÇÃO DO WINDOWS
# ============================================================

user32 = ctypes.windll.user32
kernel32 = ctypes.windll.kernel32

SW_RESTORE = 9
SW_SHOW = 5
VK_MENU = 0x12
KEYEVENTF_KEYUP = 0x0002

# Tipagem das APIs para evitar truncamento de HWND em Windows 64 bits.
user32.GetWindowThreadProcessId.argtypes = [
    wintypes.HWND, ctypes.POINTER(wintypes.DWORD)
]
user32.GetWindowThreadProcessId.restype = wintypes.DWORD

user32.GetForegroundWindow.argtypes = []
user32.GetForegroundWindow.restype = wintypes.HWND

user32.SetForegroundWindow.argtypes = [wintypes.HWND]
user32.SetForegroundWindow.restype = wintypes.BOOL

user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
user32.ShowWindow.restype = wintypes.BOOL

user32.IsIconic.argtypes = [wintypes.HWND]
user32.IsIconic.restype = wintypes.BOOL

user32.IsWindow.argtypes = [wintypes.HWND]
user32.IsWindow.restype = wintypes.BOOL

user32.IsWindowVisible.argtypes = [wintypes.HWND]
user32.IsWindowVisible.restype = wintypes.BOOL

user32.keybd_event.argtypes = [
    wintypes.BYTE, wintypes.BYTE, wintypes.DWORD, ctypes.c_size_t
]
user32.keybd_event.restype = None

user32.BringWindowToTop.argtypes = [wintypes.HWND]
user32.BringWindowToTop.restype = wintypes.BOOL

user32.SetActiveWindow.argtypes = [wintypes.HWND]
user32.SetActiveWindow.restype = wintypes.HWND

user32.SetFocus.argtypes = [wintypes.HWND]
user32.SetFocus.restype = wintypes.HWND

user32.AttachThreadInput.argtypes = [
    wintypes.DWORD, wintypes.DWORD, wintypes.BOOL
]
user32.AttachThreadInput.restype = wintypes.BOOL

kernel32.GetCurrentThreadId.argtypes = []
kernel32.GetCurrentThreadId.restype = wintypes.DWORD


# ============================================================
# CONFIGURAÇÃO DO TESSERACT OCR
# ============================================================

CAMINHO_TESSERACT = Path(
    r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

if pytesseract is None:
    raise ImportError(
        "pytesseract não está instalado. Execute: pip install pytesseract"
    )

if Image is None:
    raise ImportError(
        "Pillow não está instalado. Execute: pip install pillow"
    )

if not CAMINHO_TESSERACT.exists():
    raise FileNotFoundError(
        f"Tesseract não encontrado: {CAMINHO_TESSERACT}"
    )

pytesseract.pytesseract.tesseract_cmd = str(CAMINHO_TESSERACT)


# ============================================================
# CONFIGURAÇÕES DA JANELA ORIGINAL DO PROBUS
# ============================================================

# Título da janela (expressão regular, sem diferenciar maiúsculas).
# Exige "Seleção de Adiantamento" para não casar com outras janelas que
# apenas tenham a palavra "adiantamento" no título (editor de código,
# Bloco de Notas etc.), o que faria o robô clicar na janela errada.
TITULO_ADIANTAMENTO = r"(?i).*sele[cç][aã]o de adiantamento.*"

# Dimensões de referência da janela: 753 x 449.
TAMANHO_REFERENCIA = (753, 449)

# Campo "Valor do Documento": somente a área interna do campo, sem as
# bordas e sem tocar no campo "Saldo do Documento" logo abaixo.
REGIAO_VALOR_DOCUMENTO = (332, 61, 486, 79)

# Colunas da grade, sem as linhas separadoras (x=88 e x=199).
X_DATA = (12, 86)
X_VALOR_RECEBIDO = (92, 197)

# Grade: a primeira linha começa em y=156 e cada linha ocupa 18 px.
# A área de dados termina em y=328; abaixo dela fica a barra de rolagem.
Y_INICIO_LINHAS = 156
ALTURA_LINHA = 18
Y_FIM_GRADE = 328

# Margens aplicadas dentro de cada linha ao capturar para o OCR.
# A linha selecionada tem uma borda pontilhada de foco no topo e na base
# que, se capturada, é lida como lixo pelo OCR.
MARGEM_TOPO_LINHA = 2
MARGEM_BASE_LINHA = 3

# Centros aproximados dos botões.
PONTO_UTILIZAR = (90, 434)
PONTO_FECHAR = (696, 434)

# Área vazia da grade para estacionar o cursor sem acionar controles.
PONTO_MOUSE_SEGURO = (375, 225)

TEMPO_ESPERA_JANELA = 15
DIAS_MAXIMOS = 10

log = logging.getLogger("Faturamento")

# HWNDs cujo primeiro plano o Windows não confirmou. Evita repetir as
# tentativas de ativação (e o aviso) a cada captura de tela.
_HWNDS_SEM_CONFIRMACAO = set()


# ============================================================
# LOCALIZAÇÃO DA JANELA
# ============================================================

def _texto_janela(janela):
    """Obtém o título da janela sem interromper a busca em caso de erro."""
    try:
        return janela.window_text().strip()
    except Exception:
        return ""


def _localizar_janela_adiantamento(desktop):
    """
    Procura a janela "Seleção de Adiantamento" pelo título.
    Registra os títulos visíveis para diagnóstico quando não encontra.
    """
    try:
        janelas = desktop.windows(visible_only=True)
    except Exception:
        log.exception("Falha ao enumerar as janelas visíveis do Windows.")
        return None

    titulos = []

    for janela in janelas:
        titulo = _texto_janela(janela)

        if titulo:
            titulos.append(titulo)

        if titulo and re.match(TITULO_ADIANTAMENTO, titulo):
            try:
                if janela.is_visible():
                    log.info(
                        "Janela candidata localizada pelo título: %r | HWND=%s",
                        titulo,
                        janela.handle
                    )
                    return janela
            except Exception:
                log.debug(
                    "Não foi possível validar a janela candidata %r.",
                    titulo,
                    exc_info=True
                )

    # Registra os títulos para descobrir como o Windows identifica
    # a janela caso a busca não a encontre.
    if titulos:
        log.debug(
            "Títulos das janelas visíveis durante a busca: %s",
            " | ".join(titulos[:40])
        )

    return None


# ============================================================
# TRAZER JANELA PARA PRIMEIRO PLANO
# ============================================================

def _hwnd_int(valor):
    """Converte o retorno de uma API Win32 (int, None ou ctypes) em int."""
    if valor is None:
        return 0

    if isinstance(valor, int):
        return valor

    return int(getattr(valor, "value", 0) or 0)


def _em_primeiro_plano(hwnd_alvo):
    return _hwnd_int(user32.GetForegroundWindow()) == hwnd_alvo


def _ativar_janela(janela):
    """
    Tenta trazer a janela de adiantamento para o primeiro plano.

    Só gera exceção se a janela deixar de existir ou ficar invisível.
    Se o Windows não confirmar o primeiro plano (comum em telas modais
    do Probus), registra um aviso e segue: a janela continua visível e
    interromper aqui impediria até o clique em "Fechar".

    Returns:
        True se o primeiro plano foi confirmado; False caso contrário.
    """
    hwnd_alvo = int(janela.handle)
    hwnd = wintypes.HWND(hwnd_alvo)

    if not hwnd_alvo or not user32.IsWindow(hwnd):
        raise RuntimeError(
            "Identificador da janela de adiantamento inválido."
        )

    if not user32.IsWindowVisible(hwnd):
        raise RuntimeError(
            "A janela de adiantamento não está visível."
        )

    # Caminho rápido: já está na frente, não há o que fazer.
    if _em_primeiro_plano(hwnd_alvo):
        return True

    # Já tentamos e o Windows não confirmou; não repete a espera.
    if hwnd_alvo in _HWNDS_SEM_CONFIRMACAO:
        return False

    # Restaura a janela caso esteja minimizada.
    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, SW_RESTORE)
    else:
        user32.ShowWindow(hwnd, SW_SHOW)

    time.sleep(0.15)

    for tentativa in range(1, 4):
        try:
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
        except Exception:
            log.debug(
                "As APIs Win32 não conseguiram ativar a janela.",
                exc_info=True
            )

        time.sleep(0.20)

        if not user32.IsWindow(hwnd) or not user32.IsWindowVisible(hwnd):
            raise RuntimeError(
                "A janela de adiantamento deixou de existir "
                "ou ficou invisível."
            )

        if _em_primeiro_plano(hwnd_alvo):
            log.debug(
                "Janela de adiantamento em primeiro plano. HWND=%s",
                hwnd_alvo
            )
            return True

        # Reforço pelo pywinauto a partir da segunda tentativa.
        if tentativa >= 2:
            try:
                janela.set_focus()
            except Exception:
                log.debug(
                    "pywinauto.set_focus não confirmou a ativação.",
                    exc_info=True
                )

    _HWNDS_SEM_CONFIRMACAO.add(hwnd_alvo)

    log.warning(
        "O Windows não confirmou a janela de adiantamento em primeiro "
        "plano (alvo=%s, foreground=%s). Ela está visível; prosseguindo "
        "com a leitura.",
        hwnd_alvo,
        _hwnd_int(user32.GetForegroundWindow())
    )
    return False


# ============================================================
# ESCALA E COORDENADAS DA JANELA
# ============================================================

def _escala_janela(janela):
    ret = janela.rectangle()
    largura = ret.right - ret.left
    altura = ret.bottom - ret.top

    if largura <= 0 or altura <= 0:
        raise RuntimeError(
            "Dimensões inválidas na janela de adiantamento."
        )

    sx = largura / TAMANHO_REFERENCIA[0]
    sy = altura / TAMANHO_REFERENCIA[1]
    return ret, sx, sy


def _coordenada_tela(janela, ponto):
    ret, sx, sy = _escala_janela(janela)
    x = ret.left + round(ponto[0] * sx)
    y = ret.top + round(ponto[1] * sy)
    return x, y


def _clicar_ponto_janela(janela, ponto, descricao):
    _ativar_janela(janela)
    x, y = _coordenada_tela(janela, ponto)

    log.info(
        "Clicando em %s: coordenada de tela (%s, %s).",
        descricao, x, y
    )
    pyautogui.click(x, y)


def _mover_mouse_para_area_segura(janela):
    """
    Move o cursor para uma área vazia dentro da janela de adiantamento.
    Não executa clique; evita que o ponteiro permaneça sobre o OK
    da tela de faturamento que fica atrás da janela modal.
    """
    x, y = _coordenada_tela(janela, PONTO_MOUSE_SEGURO)
    pyautogui.moveTo(x, y, duration=0.20)
    log.debug(
        "Mouse movido para área neutra da janela de adiantamento: (%s, %s).",
        x, y
    )


# ============================================================
# CAPTURA DE REGIÕES DA JANELA
# ============================================================

def _capturar_regiao(janela, caixa):
    if Image is None:
        raise RuntimeError("Pillow não está instalado.")

    _ativar_janela(janela)
    ret, sx, sy = _escala_janela(janela)

    x1, y1, x2, y2 = caixa
    left = ret.left + round(x1 * sx)
    top = ret.top + round(y1 * sy)
    width = max(1, round((x2 - x1) * sx))
    height = max(1, round((y2 - y1) * sy))

    return pyautogui.screenshot(
        region=(left, top, width, height)
    )


# ============================================================
# OCR - PREPARAÇÃO DA IMAGEM
# ============================================================

def _preparar_imagem_ocr(imagem):
    imagem = ImageOps.grayscale(imagem)
    imagem = ImageOps.autocontrast(imagem)
    imagem = ImageEnhance.Contrast(imagem).enhance(2.0)
    imagem = imagem.resize(
        (imagem.width * 4, imagem.height * 4)
    )

    # Margem branca: o Tesseract reconhece melhor texto que não encosta
    # nas bordas da imagem (os recortes agora são justos).
    imagem = ImageOps.expand(imagem, border=16, fill=255)
    return imagem


# ============================================================
# OCR - LEITURA DE TEXTO
# ============================================================

def _ocr(imagem, whitelist):
    if pytesseract is None or Image is None:
        raise RuntimeError(
            "pytesseract e Pillow precisam estar instalados."
        )

    comando = getattr(pytesseract.pytesseract, "tesseract_cmd", "")
    if not comando or not Path(comando).exists():
        raise RuntimeError(
            "Tesseract OCR não encontrado. Caminho esperado: "
            r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        )

    preparada = _preparar_imagem_ocr(imagem)
    configuracao = (
        "--oem 3 --psm 7 "
        f"-c tessedit_char_whitelist={whitelist}"
    )

    texto = pytesseract.image_to_string(
        preparada,
        lang="por",
        config=configuracao
    ).strip()

    # Segunda tentativa com imagem binarizada.
    if not texto:
        binaria = preparada.point(
            lambda pixel: 255 if pixel > 160 else 0
        )
        texto = pytesseract.image_to_string(
            binaria,
            lang="por",
            config=configuracao
        ).strip()

    log.debug("OCR | idioma=por | texto=%r", texto)
    return texto


# ============================================================
# CONVERSÃO DE DATA
# ============================================================

def _converter_data(texto):
    if not texto:
        return None

    texto = texto.strip().replace(" ", "")
    texto = texto.replace("O", "0").replace("o", "0")

    encontrados = re.findall(
        r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})",
        texto
    )

    if not encontrados:
        return None

    dia, mes, ano = encontrados[0]

    try:
        return datetime.strptime(
            f"{int(dia):02d}/{int(mes):02d}/{ano}",
            "%d/%m/%Y"
        ).date()
    except ValueError:
        return None


def _normalizar_data_emissao(valor):
    if valor is None:
        return date.today()

    if isinstance(valor, datetime):
        return valor.date()

    if isinstance(valor, date):
        return valor

    if isinstance(valor, str):
        data_convertida = _converter_data(valor)
        if data_convertida is not None:
            return data_convertida

    raise ValueError(
        "Data de emissão inválida. Informe date, datetime "
        "ou texto no formato DD/MM/AAAA."
    )


# ============================================================
# CONVERSÃO DE VALOR MONETÁRIO
# ============================================================

def _converter_valor(texto):
    if not texto:
        return None

    texto = texto.strip().replace(" ", "")
    texto = texto.replace("R$", "")

    encontrados = re.findall(r"\d[\d.,]*", texto)

    if not encontrados:
        return None

    numero = encontrados[0]

    # Formato brasileiro:
    # 1.234,56 -> 1234.56
    # 464,40   -> 464.40
    # 1234     -> 1234.00
    if "," in numero:
        numero = numero.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(?:\.\d{3})+", numero):
        numero = numero.replace(".", "")

    try:
        return Decimal(numero).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        return None


# ============================================================
# LER VALOR DO DOCUMENTO
# ============================================================

def _ler_valor_documento(janela):
    imagem = _capturar_regiao(
        janela, REGIAO_VALOR_DOCUMENTO
    )
    texto = _ocr(imagem, whitelist="0123456789.,")

    valor = _converter_valor(texto)
    if valor is None:
        raise RuntimeError(
            "Não foi possível ler o Valor do Documento. "
            f"Texto reconhecido pelo OCR: {texto!r}"
        )

    log.info(
        "Valor do Documento identificado: R$ %s | OCR: %s",
        valor, texto
    )
    return valor


# ============================================================
# LER DATA E VALOR RECEBIDO DE CADA LINHA DA GRADE
# ============================================================

def _ler_linhas_visiveis(janela):
    linhas = []
    y = float(Y_INICIO_LINHAS)
    indice_visual = 0

    while y + ALTURA_LINHA <= Y_FIM_GRADE:
        indice_visual += 1

        # Limites da linha inteira (usados para o clique de seleção).
        topo_linha = round(y)
        base_linha = round(y + ALTURA_LINHA)

        # Limites da captura para o OCR, sem as bordas da linha.
        y1 = topo_linha + MARGEM_TOPO_LINHA
        y2 = base_linha - MARGEM_BASE_LINHA

        imagem_data = _capturar_regiao(
            janela,
            (X_DATA[0], y1, X_DATA[1], y2)
        )
        imagem_valor = _capturar_regiao(
            janela,
            (X_VALOR_RECEBIDO[0], y1, X_VALOR_RECEBIDO[1], y2)
        )

        texto_data = _ocr(
            imagem_data, whitelist="0123456789/.-"
        )
        texto_valor = _ocr(
            imagem_valor, whitelist="0123456789.,"
        )

        data_recebimento = _converter_data(texto_data)
        valor_recebido = _converter_valor(texto_valor)

        # Só ignora a linha quando ambas as regiões estão vazias.
        if not texto_data and not texto_valor:
            y += ALTURA_LINHA
            continue

        linhas.append({
            "indice_visual": indice_visual,
            "data": data_recebimento,
            "valor": valor_recebido,
            "ocr_data": texto_data,
            "ocr_valor": texto_valor,
            "y_centro": (topo_linha + base_linha) / 2,
        })

        y += ALTURA_LINHA

    log.info(
        "Total de linhas com algum conteúdo OCR: %s",
        len(linhas)
    )
    return linhas


# ============================================================
# FECHAR JANELA - BOTÃO FECHAR
# ============================================================

def _fechar_janela(janela):
    _clicar_ponto_janela(
        janela, PONTO_FECHAR, "Fechar"
    )
    time.sleep(1)

    try:
        if not janela.is_visible():
            log.info("Janela de adiantamento fechada com sucesso.")
            return True
    except Exception:
        log.info(
            "Janela de adiantamento deixou de existir/ficar visível."
        )
        return True

    log.warning(
        "O clique em Fechar foi enviado, mas a janela ainda aparece visível."
    )
    return False


# ============================================================
# UTILIZAR ADIANTAMENTO - BOTÃO AZUL
# ============================================================

def _utilizar_linha(janela, linha):
    _ativar_janela(janela)
    time.sleep(0.3)

    # Primeiro seleciona a linha validada.
    x, y = _coordenada_tela(
        janela, (55, linha["y_centro"])
    )
    log.info(
        "Selecionando linha %s da grade em (%s, %s).",
        linha["indice_visual"], x, y
    )
    pyautogui.click(x, y)
    time.sleep(0.5)

    # Depois clica no botão Utilizar Adiantamento.
    _clicar_ponto_janela(
        janela, PONTO_UTILIZAR, "Utilizar Adiantamento"
    )
    time.sleep(2)

    log.info(
        "Clique em Utilizar Adiantamento enviado para a linha %s.",
        linha["indice_visual"]
    )
    return True


# ============================================================
# FUNÇÃO PRINCIPAL - TRATAR TELA DE ADIANTAMENTO
# ============================================================

def tratar_tela_adiantamento(
    timeout=TEMPO_ESPERA_JANELA,
    data_emissao=None
):
    """
    Localiza e trata a janela de seleção de adiantamento.

    Args:
        timeout: segundos aguardando a janela aparecer.
        data_emissao: date, datetime ou texto DD/MM/AAAA.
                      Se omitida, utiliza date.today().

    Returns:
        True: clique em Utilizar Adiantamento enviado.
        False: janela ausente, sem correspondência ou fechada
               por segurança.
    """
    desktop = Desktop(backend="win32")
    inicio = time.monotonic()
    janela = None
    ultimo_log_titulos = 0

    _HWNDS_SEM_CONFIRMACAO.clear()

    log.info(
        "Aguardando a janela Seleção de Adiantamento por até %s segundos...",
        timeout
    )

    # --------------------------------------------------------
    # LOCALIZAR A JANELA
    # --------------------------------------------------------

    while time.monotonic() - inicio < timeout:
        janela = _localizar_janela_adiantamento(desktop)

        if janela is not None:
            break

        # A enumeração dos títulos é registrada em nível DEBUG
        # pela função de busca. Este aviso marca a continuidade da espera.
        agora = time.monotonic()
        if agora - ultimo_log_titulos >= 5:
            log.info(
                "A janela de adiantamento ainda não foi identificada; "
                "continuando a busca."
            )
            ultimo_log_titulos = agora

        time.sleep(0.5)

    if janela is None:
        log.warning(
            "Janela Seleção de Adiantamento não localizada após %s segundos. "
            "O faturamento continuará normalmente.",
            timeout
        )
        return False

    log.info(
        "Janela Seleção de Adiantamento localizada. Título=%r | HWND=%s",
        _texto_janela(janela),
        janela.handle
    )

    try:
        # ----------------------------------------------------
        # TRAZER JANELA PARA FRENTE
        # ----------------------------------------------------

        _ativar_janela(janela)
        time.sleep(0.3)
        _mover_mouse_para_area_segura(janela)
        time.sleep(0.2)

        # ----------------------------------------------------
        # DATA DE EMISSÃO DA NOTA
        # ----------------------------------------------------

        data_base = _normalizar_data_emissao(data_emissao)
        log.info(
            "Data de emissão usada na comparação: %s",
            data_base.strftime("%d/%m/%Y")
        )

        # ----------------------------------------------------
        # LER VALOR DO DOCUMENTO
        # ----------------------------------------------------

        valor_documento = _ler_valor_documento(janela)

        # ----------------------------------------------------
        # LER ADIANTAMENTOS
        # ----------------------------------------------------

        linhas = _ler_linhas_visiveis(janela)

        if not linhas:
            log.warning(
                "Nenhuma linha com conteúdo foi identificada. "
                "Clicando em Fechar."
            )
            _fechar_janela(janela)
            return False

        # ----------------------------------------------------
        # VALIDAR SE TODAS AS LINHAS FORAM LIDAS
        # ----------------------------------------------------

        for linha in linhas:
            log.info(
                "Linha %s | OCR data=%r | OCR valor=%r | "
                "data=%s | valor=%s",
                linha["indice_visual"],
                linha["ocr_data"],
                linha["ocr_valor"],
                linha["data"],
                linha["valor"]
            )

            if linha["data"] is None or linha["valor"] is None:
                log.error(
                    "LEITURA OCR INCOMPLETA. Linha %s | data=%r | "
                    "valor=%r. Nenhum adiantamento será utilizado.",
                    linha["indice_visual"],
                    linha["ocr_data"],
                    linha["ocr_valor"]
                )
                _fechar_janela(janela)
                return False

        # ----------------------------------------------------
        # VALIDAR CADA LINHA
        # ----------------------------------------------------

        elegiveis = []

        for linha in linhas:
            data_recebimento = linha["data"]
            valor_recebido = linha["valor"]

            dias = (data_base - data_recebimento).days
            data_valida = 0 <= dias <= DIAS_MAXIMOS
            valor_exato = valor_recebido == valor_documento

            log.info(
                "Validação linha %s | diferença=%s dias | "
                "data válida=%s | valor exato=%s",
                linha["indice_visual"],
                dias,
                data_valida,
                valor_exato
            )

            if data_valida and valor_exato:
                elegiveis.append(linha)

        # ----------------------------------------------------
        # NENHUM ADIANTAMENTO ELEGÍVEL
        # ----------------------------------------------------

        if not elegiveis:
            log.warning(
                "Nenhum adiantamento atende simultaneamente "
                "às condições de data e valor. Clicando em Fechar."
            )
            _fechar_janela(janela)
            return False

        # ----------------------------------------------------
        # ESCOLHER O MAIS RECENTE
        # ----------------------------------------------------

        escolhida = max(
            elegiveis,
            key=lambda item: item["data"]
        )

        log.info(
            "Adiantamento elegível escolhido: data=%s | "
            "valor=%s | linha=%s",
            escolhida["data"],
            escolhida["valor"],
            escolhida["indice_visual"]
        )

        # ----------------------------------------------------
        # UTILIZAR ADIANTAMENTO
        # ----------------------------------------------------

        return _utilizar_linha(janela, escolhida)

    except Exception:
        log.exception(
            "Falha ao validar a tela de adiantamento. "
            "Por segurança, nenhum adiantamento será utilizado."
        )

        # Se houver falha na leitura ou validação, tenta fechar.
        try:
            _fechar_janela(janela)
        except Exception:
            log.exception(
                "Também ocorreu uma falha ao clicar em Fechar."
            )

        return False
