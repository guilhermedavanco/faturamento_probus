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
    from PIL import Image, ImageEnhance, ImageOps, ImageStat
except ImportError:
    pytesseract = None
    Image = None
    ImageEnhance = None
    ImageOps = None
    ImageStat = None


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

# --- APIs extras para forçar o primeiro plano e conferir o topo ---
SWP_NOSIZE = 0x0001
SWP_NOMOVE = 0x0002
SWP_SHOWWINDOW = 0x0040
HWND_TOPMOST = wintypes.HWND(-1)
HWND_NOTOPMOST = wintypes.HWND(-2)
GA_ROOT = 2
GW_OWNER = 4
WM_CLOSE = 0x0010

user32.SetWindowPos.argtypes = [
    wintypes.HWND, wintypes.HWND,
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    wintypes.UINT
]
user32.SetWindowPos.restype = wintypes.BOOL

user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
user32.GetAncestor.restype = wintypes.HWND

user32.GetWindow.argtypes = [wintypes.HWND, wintypes.UINT]
user32.GetWindow.restype = wintypes.HWND

user32.WindowFromPoint.argtypes = [wintypes.POINT]
user32.WindowFromPoint.restype = wintypes.HWND

user32.PostMessageW.argtypes = [
    wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
]
user32.PostMessageW.restype = wintypes.BOOL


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

# Faixa da coluna "Val. Receb." usada para ver o destaque (azul) da linha
# selecionada. Os valores ficam alinhados à direita, então o início da
# coluna é só fundo: branco na linha normal, azul na selecionada.
X_AMOSTRA_DESTAQUE = (95, 110)

# Um canal de cor médio abaixo disto indica fundo não branco (destaque).
LIMIAR_FUNDO_BRANCO = 225

# Área vazia FORA da grade (à direita do "Valor do Documento"). Depois de
# clicar numa linha, o Probus mostra uma dica (tooltip) que cobre a linha
# enquanto o mouse continua sobre a grade; tirar o mouse da grade a fecha.
PONTO_MOUSE_FORA_GRADE = (650, 95)

# Tempo máximo aguardando uma dica/tooltip sumir de cima da tela.
TEMPO_SOBREPOSICAO = 3.0

# Área vazia da grade para estacionar o cursor sem acionar controles.
PONTO_MOUSE_SEGURO = (375, 225)

# Tempo máximo aguardando a tela. A busca termina antes se o Probus
# mostrar "Faturamento concluído!" (sinal de que não houve adiantamento).
# O log mostrou a tela surgindo aos 14 s, então 15 s era curto demais.
TEMPO_ESPERA_JANELA = 120

TITULO_INFORMACAO = r"(?i).*informa[cç][aã]o.*"

# Confirmação aberta pelo Probus após "Utilizar Adiantamento".
TITULO_DATAS_MOVIMENTACAO = r"(?i).*datas da movimenta[cç][aã]o.*"
TEMPO_ESPERA_DATAS = 15

# Ordem dos campos de data na tela "Datas da Movimentação", de cima
# para baixo, como aparecem na captura real.
CAMPOS_DATAS_MOVIMENTACAO = (
    "emissao_titulo",
    "entrada_titulo",
    "vencimento_titulo",
    "receb_antecipacao",
    "credito_antecipacao",
    "data_operacao",
    "data_credito",
)
DIAS_MAXIMOS = 10

log = logging.getLogger("Faturamento")

# HWNDs cujo primeiro plano o Windows não confirmou. Evita repetir as
# tentativas de ativação (e o aviso) a cada captura de tela.
_HWNDS_SEM_CONFIRMACAO = set()

# Como terminou a última chamada de tratar_tela_adiantamento:
# "concluido" (Probus terminou), "ausente" (tempo esgotado) ou
# "tratada" (havia uma tela e ela foi processada).
_ESTADO = {"motivo": None, "janela": None}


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


def _forcar_primeiro_plano(hwnd):
    """
    Combina os contornos conhecidos para a trava de foco do Windows:
    anexa a entrada das threads, alterna "sempre no topo" e ativa.
    """
    hwnd_frente = user32.GetForegroundWindow()
    thread_atual = kernel32.GetCurrentThreadId()
    thread_alvo = user32.GetWindowThreadProcessId(hwnd, None)
    thread_frente = (
        user32.GetWindowThreadProcessId(hwnd_frente, None)
        if hwnd_frente else 0
    )

    anexadas = []
    try:
        for thread in {thread_alvo, thread_frente}:
            if thread and thread != thread_atual:
                if user32.AttachThreadInput(thread_atual, thread, True):
                    anexadas.append(thread)

        flags = SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW
        user32.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, flags)
        user32.SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, flags)
        user32.BringWindowToTop(hwnd)
        user32.SetForegroundWindow(hwnd)
        user32.SetActiveWindow(hwnd)
    finally:
        for thread in anexadas:
            user32.AttachThreadInput(thread_atual, thread, False)


def _ativar_janela(janela):
    """
    Traz a janela de adiantamento para o primeiro plano.

    Tentativa 1: ativa a própria janela.
    Tentativa 2: ativa antes a janela "dona" (tela do Probus que abriu a
                 modal) e depois a modal; o Windows costuma aceitar melhor.
    Tentativa 3: repete com um toque na tecla ALT, que libera a trava de
                 foco do Windows.

    Returns:
        True se o primeiro plano foi confirmado; False caso contrário.
        Mesmo com False, as capturas e cliques só acontecem se a janela
        estiver de fato visível no topo (ver _garantir_no_topo).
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

    if _em_primeiro_plano(hwnd_alvo):
        return True

    if hwnd_alvo in _HWNDS_SEM_CONFIRMACAO:
        return False

    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, SW_RESTORE)
    else:
        user32.ShowWindow(hwnd, SW_SHOW)

    time.sleep(0.15)

    for tentativa in range(1, 4):
        try:
            if tentativa >= 2:
                dona = user32.GetWindow(hwnd, GW_OWNER)
                if _hwnd_int(dona):
                    _forcar_primeiro_plano(dona)
                    time.sleep(0.15)

            if tentativa == 3:
                user32.keybd_event(VK_MENU, 0, 0, 0)
                user32.keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, 0)

            _forcar_primeiro_plano(hwnd)
        except Exception:
            log.debug(
                "Falha nas APIs Win32 ao ativar a janela (tentativa %s).",
                tentativa,
                exc_info=True
            )

        time.sleep(0.25)

        if not user32.IsWindow(hwnd) or not user32.IsWindowVisible(hwnd):
            raise RuntimeError(
                "A janela de adiantamento deixou de existir "
                "ou ficou invisível."
            )

        if _em_primeiro_plano(hwnd_alvo):
            log.info(
                "Janela de adiantamento em primeiro plano "
                "(tentativa %s). HWND=%s",
                tentativa,
                hwnd_alvo
            )
            return True

    _HWNDS_SEM_CONFIRMACAO.add(hwnd_alvo)

    log.warning(
        "O Windows não confirmou a janela de adiantamento em primeiro "
        "plano (alvo=%s, foreground=%s). As leituras e cliques só serão "
        "feitos se ela estiver visível no topo.",
        hwnd_alvo,
        _hwnd_int(user32.GetForegroundWindow())
    )
    return False


def _janela_no_topo_no_ponto(janela, ponto):
    """
    Confere se, na coordenada informada (pixels da janela), quem aparece
    na tela é realmente a janela de adiantamento e não outra por cima.
    """
    x, y = _coordenada_tela(janela, ponto)
    hwnd_ponto = user32.WindowFromPoint(wintypes.POINT(x, y))

    if not _hwnd_int(hwnd_ponto):
        return False

    raiz = _hwnd_int(user32.GetAncestor(hwnd_ponto, GA_ROOT))
    return raiz == int(janela.handle)


def _garantir_no_topo(janela, ponto, descricao):
    """
    Ativa a janela e garante que o ponto está visível antes de capturar
    ou clicar. Sem isso, o OCR leria (e o clique cairia em) outra janela.
    """
    _ativar_janela(janela)

    if _janela_no_topo_no_ponto(janela, ponto):
        return

    # Uma nova rodada completa de ativação antes de desistir.
    _HWNDS_SEM_CONFIRMACAO.discard(int(janela.handle))
    _ativar_janela(janela)
    time.sleep(0.3)

    # Dicas (tooltips) do Probus somem sozinhas em poucos segundos;
    # espera antes de concluir que outra janela está por cima.
    inicio = time.monotonic()
    while time.monotonic() - inicio < TEMPO_SOBREPOSICAO:
        if _janela_no_topo_no_ponto(janela, ponto):
            return
        time.sleep(0.2)

    raise RuntimeError(
        f"A janela de adiantamento está coberta por outra janela "
        f"em {descricao}; leitura/clique cancelados por segurança."
    )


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
    _garantir_no_topo(janela, ponto, descricao)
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

    x1, y1, x2, y2 = caixa
    _garantir_no_topo(
        janela,
        ((x1 + x2) / 2, (y1 + y2) / 2),
        f"região de captura {caixa}"
    )
    ret, sx, sy = _escala_janela(janela)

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
    try:
        _clicar_ponto_janela(
            janela, PONTO_FECHAR, "Fechar"
        )
    except RuntimeError:
        # Se o botão estiver coberto, NÃO clica na coordenada (o clique
        # cairia em outra janela). Envia o pedido de fechamento direto
        # para a janela, que equivale a fechar sem utilizar adiantamento.
        log.warning(
            "Botão Fechar coberto por outra janela; enviando WM_CLOSE "
            "diretamente para a tela de adiantamento."
        )
        user32.PostMessageW(
            wintypes.HWND(int(janela.handle)), WM_CLOSE, 0, 0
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
# TELA "DATAS DA MOVIMENTAÇÃO" (APÓS UTILIZAR ADIANTAMENTO)
# ============================================================

def _aguardar_janela(titulo_regex, timeout):
    desktop = Desktop(backend="win32")
    inicio = time.monotonic()

    while time.monotonic() - inicio < timeout:
        try:
            for janela in desktop.windows(
                title_re=titulo_regex, visible_only=True
            ):
                return janela
        except Exception:
            pass
        time.sleep(0.3)

    return None


def _ler_datas_movimentacao(janela_datas):
    """
    Lê os campos de data pelos controles do Windows (sem OCR).
    Agrupa por linha (posição vertical) e associa na ordem da tela.
    Retorna dict campo -> date, ou None se a leitura não bater.
    """
    por_linha = {}

    for controle in janela_datas.descendants():
        try:
            texto = controle.window_text().strip()
            data = _converter_data(texto)
            if data is None:
                continue
            topo = controle.rectangle().top
        except Exception:
            continue

        # Controles compostos (campo + botão de calendário) podem repetir
        # o texto; agrupa pelo topo com tolerância de 6 px.
        chave = next(
            (t for t in por_linha if abs(t - topo) <= 6), topo
        )
        por_linha.setdefault(chave, data)

    datas = [por_linha[t] for t in sorted(por_linha)]

    if len(datas) != len(CAMPOS_DATAS_MOVIMENTACAO):
        log.warning(
            "Datas da Movimentação: esperados %s campos de data, "
            "lidos %s: %s",
            len(CAMPOS_DATAS_MOVIMENTACAO),
            len(datas),
            [d.strftime("%d/%m/%Y") for d in datas]
        )
        return None

    return dict(zip(CAMPOS_DATAS_MOVIMENTACAO, datas))


def _clicar_ok_datas(janela_datas):
    _ativar_janela(janela_datas)

    for controle in janela_datas.descendants():
        try:
            texto = controle.window_text().replace("&", "").strip()
            if (
                texto.casefold() == "ok"
                and controle.is_visible()
                and controle.is_enabled()
            ):
                controle.click_input()
                log.info("OK da tela Datas da Movimentação clicado.")
                return True
        except Exception:
            continue

    # Alternativa: Enter aciona o botão padrão (OK) da tela.
    log.warning(
        "Botão OK não exposto como controle; usando Enter na tela "
        "Datas da Movimentação."
    )
    _ativar_janela(janela_datas)
    if not _em_primeiro_plano(int(janela_datas.handle)):
        raise RuntimeError(
            "Tela Datas da Movimentação fora do primeiro plano; "
            "Enter não enviado por segurança."
        )
    pyautogui.press("enter")
    return True


def _cancelar_datas(janela_datas):
    log.warning("Cancelando a tela Datas da Movimentação.")
    user32.PostMessageW(
        wintypes.HWND(int(janela_datas.handle)), WM_CLOSE, 0, 0
    )
    time.sleep(1)


def _confirmar_datas_movimentacao(janela_adiant, linha, data_base):
    """
    Trata a tela "Datas da Movimentação":
      - confere a data de recebimento e a emissão contra a regra 1;
      - mantém Data Operação / Data Crédito como o Probus sugeriu;
      - clica OK.
    Se os campos não puderem ser lidos, segue com OK, pois as regras já
    foram validadas na tela anterior. Se forem lidos e contrariarem as
    regras, cancela e fecha a tela de adiantamento.
    """
    janela_datas = _aguardar_janela(
        TITULO_DATAS_MOVIMENTACAO, TEMPO_ESPERA_DATAS
    )

    if janela_datas is None:
        log.info(
            "Tela Datas da Movimentação não apareceu em %s s; "
            "seguindo.", TEMPO_ESPERA_DATAS
        )
        return True

    log.info("Tela Datas da Movimentação localizada.")
    datas = _ler_datas_movimentacao(janela_datas)

    if datas is None:
        log.warning(
            "Não foi possível ler as datas pelos controles; as regras "
            "já foram validadas na Seleção de Adiantamento. Clicando OK."
        )
        return _clicar_ok_datas(janela_datas)

    log.info(
        "Datas da Movimentação | %s",
        " | ".join(
            f"{campo}={valor.strftime('%d/%m/%Y')}"
            for campo, valor in datas.items()
        )
    )

    receb = datas["receb_antecipacao"]
    emissao = datas["emissao_titulo"]
    dias = (emissao - receb).days

    problemas = []
    if receb != linha["data"]:
        problemas.append(
            f"data de recebimento {receb:%d/%m/%Y} difere da linha "
            f"escolhida {linha['data']:%d/%m/%Y}"
        )
    if emissao != data_base:
        problemas.append(
            f"emissão do título {emissao:%d/%m/%Y} difere da emissão "
            f"usada {data_base:%d/%m/%Y}"
        )
    if not 0 <= dias <= DIAS_MAXIMOS:
        problemas.append(f"diferença de {dias} dias fora da regra")

    if problemas:
        log.error(
            "Datas da Movimentação NÃO conferem: %s. "
            "Adiantamento não será utilizado.", "; ".join(problemas)
        )
        _cancelar_datas(janela_datas)
        _fechar_janela(janela_adiant)
        return False

    log.info(
        "Datas conferidas (diferença=%s dias). Confirmando com OK.", dias
    )
    _clicar_ok_datas(janela_datas)
    time.sleep(1)

    try:
        if janela_datas.is_visible():
            log.warning("A tela Datas da Movimentação continua aberta.")
            return False
    except Exception:
        pass

    return True


# ============================================================
# CONFERIR A LINHA SELECIONADA ANTES DE UTILIZAR
# ============================================================

def _limites_linha(linha):
    topo = round(linha["y_centro"] - ALTURA_LINHA / 2)
    return topo, topo + ALTURA_LINHA


def _cor_media_fundo_linha(janela, linha):
    topo, base = _limites_linha(linha)
    imagem = _capturar_regiao(
        janela,
        (X_AMOSTRA_DESTAQUE[0], topo + 4, X_AMOSTRA_DESTAQUE[1], base - 4)
    ).convert("RGB")

    return tuple(round(media) for media in ImageStat.Stat(imagem).mean)


def _linha_destacada(cor):
    return min(cor) < LIMIAR_FUNDO_BRANCO


PASTA_DEBUG_OCR = Path(__file__).resolve().parent / "debug_ocr"


def _salvar_debug(imagem, nome):
    try:
        PASTA_DEBUG_OCR.mkdir(exist_ok=True)
        caminho = PASTA_DEBUG_OCR / (
            f"{datetime.now():%Y%m%d_%H%M%S}_{nome}.png"
        )
        imagem.save(caminho)
        log.info("Imagem do OCR salva para análise: %s", caminho)
    except Exception:
        log.debug("Não foi possível salvar a imagem de debug.", exc_info=True)


def _ocr_variantes(imagem, whitelist):
    """
    Lê a mesma imagem de várias formas. Linhas selecionadas têm fundo
    azul, e o tratamento padrão às vezes falha nelas; invertendo as
    cores ou mudando o limiar o Tesseract costuma acertar.
    """
    textos = [_ocr(imagem, whitelist)]

    preparada = _preparar_imagem_ocr(imagem)
    configuracao = (
        "--oem 3 --psm 7 "
        f"-c tessedit_char_whitelist={whitelist}"
    )
    variantes = [
        ImageOps.invert(preparada),
        preparada.point(lambda p: 255 if p > 120 else 0),
        preparada.point(lambda p: 255 if p > 200 else 0),
    ]

    for variante in variantes:
        try:
            textos.append(
                pytesseract.image_to_string(
                    variante, lang="por", config=configuracao
                ).strip()
            )
        except Exception:
            continue

    return textos


def _reler_linha(janela, linha, tentativas=3):
    """
    Relê data e valor da linha (até 3 vezes, com variações de imagem).
    Retorna (data, valor, texto_data, texto_valor). Data/valor vêm None
    quando nenhuma leitura completa foi obtida.
    """
    topo, base = _limites_linha(linha)
    y1 = topo + MARGEM_TOPO_LINHA
    y2 = base - MARGEM_BASE_LINHA

    texto_data = texto_valor = ""
    data_lida = valor_lido = None

    for tentativa in range(1, tentativas + 1):
        img_data = _capturar_regiao(janela, (X_DATA[0], y1, X_DATA[1], y2))
        img_valor = _capturar_regiao(
            janela, (X_VALOR_RECEBIDO[0], y1, X_VALOR_RECEBIDO[1], y2)
        )

        datas = [
            (t, _converter_data(t))
            for t in _ocr_variantes(img_data, "0123456789/.-")
        ]
        # Só aceita valor "completo": dígitos, vírgula e 2 centavos.
        textos_valor = _ocr_variantes(img_valor, "0123456789.,")
        valores = [
            (t, _converter_valor(t))
            for t in textos_valor
            if re.search(r"\d,\d{2}$", t.replace(" ", ""))
        ]

        # Prioriza a leitura que confere com a linha escolhida; se não
        # houver, guarda a primeira leitura completa encontrada.
        for texto, data in datas:
            if data == linha["data"]:
                texto_data, data_lida = texto, data
                break
        else:
            completas = [(t, d) for t, d in datas if d is not None]
            if completas:
                texto_data, data_lida = completas[0]

        for texto, valor in valores:
            if valor == linha["valor"]:
                texto_valor, valor_lido = texto, valor
                break
        else:
            completos = [(t, v) for t, v in valores if v is not None]
            if completos:
                texto_valor, valor_lido = completos[0]
            else:
                texto_valor = " | ".join(t for t in textos_valor if t)

        if data_lida == linha["data"] and valor_lido == linha["valor"]:
            break

        if tentativa == tentativas:
            _salvar_debug(img_data, f"linha{linha['indice_visual']}_data")
            _salvar_debug(img_valor, f"linha{linha['indice_visual']}_valor")
        else:
            time.sleep(0.4)

    return data_lida, valor_lido, texto_data, texto_valor


def _aguardar_linha_descoberta(janela, linha):
    """Espera a linha ficar livre de dicas/tooltips (até alguns segundos)."""
    topo, base = _limites_linha(linha)
    centro_y = (topo + base) / 2
    pontos = [
        ((X_DATA[0] + X_DATA[1]) / 2, centro_y),
        ((X_VALOR_RECEBIDO[0] + X_VALOR_RECEBIDO[1]) / 2, centro_y),
        ((X_AMOSTRA_DESTAQUE[0] + X_AMOSTRA_DESTAQUE[1]) / 2, centro_y),
    ]

    inicio = time.monotonic()
    while time.monotonic() - inicio < TEMPO_SOBREPOSICAO:
        if all(_janela_no_topo_no_ponto(janela, p) for p in pontos):
            time.sleep(0.2)   # deixa o Probus redesenhar a linha
            return True
        time.sleep(0.2)

    log.warning(
        "A linha %s continua coberta (dica do Probus?) após %.0f s.",
        linha["indice_visual"], TEMPO_SOBREPOSICAO
    )
    return False


def _confirmar_linha_selecionada(janela, linha, todas_linhas):
    """
    Depois do clique na linha e ANTES de clicar em Utilizar:
      1. relê pelo OCR a data e o valor da linha clicada e exige que
         sejam os mesmos da linha escolhida (valor = Valor do Documento);
      2. confere que a linha clicada está destacada (selecionada);
      3. confere que nenhuma outra linha está destacada.
    Qualquer falha -> não utiliza.
    """
    data_relida, valor_relido, texto_data, texto_valor = (
        _reler_linha(janela, linha)
    )

    if data_relida is not None and data_relida != linha["data"]:
        log.error(
            "RELEITURA NÃO CONFERE: data relida %s difere da escolhida %s.",
            data_relida, linha["data"]
        )
        return False

    if valor_relido is not None and valor_relido != linha["valor"]:
        # Leu um valor completo (com centavos) e ele é outro:
        # a linha selecionada é a errada.
        log.error(
            "RELEITURA NÃO CONFERE: valor relido %s difere do escolhido %s.",
            valor_relido, linha["valor"]
        )
        return False

    releitura_ok = (
        data_relida == linha["data"] and valor_relido == linha["valor"]
    )

    if not releitura_ok:
        # OCR ilegível no fundo azul. Não é divergência: a decisão passa
        # a depender só do destaque (linha certa e única selecionada),
        # usando os valores lidos antes do clique.
        log.warning(
            "Releitura ilegível na linha selecionada (data=%r valor=%r). "
            "Conferindo pela seleção destacada.",
            texto_data, texto_valor
        )

    cor_escolhida = _cor_media_fundo_linha(janela, linha)
    log.info(
        "Linha %s | releitura %s | cor de fundo=%s",
        linha["indice_visual"],
        "OK" if releitura_ok else "ilegível",
        cor_escolhida
    )

    if not _linha_destacada(cor_escolhida):
        log.error(
            "A linha %s não aparece selecionada (cor de fundo %s). "
            "Adiantamento não será utilizado.",
            linha["indice_visual"], cor_escolhida
        )
        return False

    for outra in todas_linhas:
        if outra is linha:
            continue

        cor_outra = _cor_media_fundo_linha(janela, outra)
        if _linha_destacada(cor_outra):
            log.error(
                "Outra linha (%s, valor=%s) também aparece selecionada "
                "(cor de fundo %s). Adiantamento não será utilizado.",
                outra["indice_visual"], outra["valor"], cor_outra
            )
            return False

    log.info(
        "Linha selecionada conferida: somente a linha %s (valor %s) "
        "está selecionada.",
        linha["indice_visual"], linha["valor"]
    )
    return True


# ============================================================
# UTILIZAR ADIANTAMENTO - BOTÃO AZUL
# ============================================================

def _utilizar_linha(janela, linha, data_base, todas_linhas):
    # Primeiro seleciona a linha validada (com conferência de topo).
    _clicar_ponto_janela(
        janela,
        (55, linha["y_centro"]),
        f"linha {linha['indice_visual']} da grade"
    )
    time.sleep(0.5)

    # Tira o mouse de cima da grade: isso fecha a dica (tooltip) que o
    # Probus mostra sobre a linha clicada e que atrapalhava o OCR.
    x, y = _coordenada_tela(janela, PONTO_MOUSE_FORA_GRADE)
    pyautogui.moveTo(x, y, duration=0.15)
    _aguardar_linha_descoberta(janela, linha)

    if not _confirmar_linha_selecionada(janela, linha, todas_linhas):
        _fechar_janela(janela)
        return False

    # Depois clica no botão Utilizar Adiantamento.
    _clicar_ponto_janela(
        janela, PONTO_UTILIZAR, "Utilizar Adiantamento"
    )
    time.sleep(1)

    log.info(
        "Clique em Utilizar Adiantamento enviado para a linha %s.",
        linha["indice_visual"]
    )

    # O Probus abre a confirmação "Datas da Movimentação".
    return _confirmar_datas_movimentacao(janela, linha, data_base)


# ============================================================
# PROBUS JÁ CONCLUIU O FATURAMENTO?
# ============================================================

def _faturamento_ja_concluiu(desktop):
    """
    True se a mensagem "Faturamento concluído!" já está na tela, ou seja,
    o Probus seguiu sem abrir a tela de adiantamento. Apenas detecta;
    quem clica no OK continua sendo aguardar_conclusao_probus().
    """
    try:
        janelas = desktop.windows(
            title_re=TITULO_INFORMACAO, visible_only=True
        )
    except Exception:
        return False

    for janela_info in janelas:
        try:
            textos = " ".join(
                c.window_text() for c in janela_info.descendants()
            ).casefold()
        except Exception:
            continue

        if "faturamento concluído" in textos:
            return True

    return False


# ============================================================
# VALIDAÇÃO TELA x BANCO (FASE 1: SOMENTE REGISTRA)
# ============================================================

def _comparar_com_banco(linhas, dados_banco):
    """
    Compara os adiantamentos lidos pelo OCR com os do banco e registra
    divergências no log. NÃO altera a decisão: a tela continua mandando
    até a validação lado a lado ser aprovada.

    dados_banco: lista de dicts {"data": date, "valor": Decimal}
                 ou None quando a consulta não está configurada.
    """
    if dados_banco is None:
        return

    tela = {(linha["data"], linha["valor"]) for linha in linhas}
    banco = {(item["data"], item["valor"]) for item in dados_banco}

    so_tela = sorted(tela - banco)
    so_banco = sorted(banco - tela)

    if not so_tela and not so_banco:
        log.info(
            "VALIDAÇÃO TELA x BANCO: OK (%s adiantamento(s) iguais).",
            len(tela)
        )
        return

    # Observação: a grade só mostra as linhas visíveis sem rolagem;
    # itens "só no banco" podem estar abaixo da área visível.
    log.warning(
        "VALIDAÇÃO TELA x BANCO: DIVERGÊNCIA | só na tela=%s | "
        "só no banco=%s",
        [(d.strftime("%d/%m/%Y"), str(v)) for d, v in so_tela],
        [(d.strftime("%d/%m/%Y"), str(v)) for d, v in so_banco]
    )


# ============================================================
# IDENTIFICAÇÃO DA NOTA NA TELA (SOMENTE PARA O LOG)
# ============================================================

def _registrar_documento_a_quitar(janela):
    """Registra no log o "Documento a Quitar" (ex.: NFE 562462)."""
    try:
        for controle in janela.descendants():
            texto = controle.window_text().strip()
            if re.search(r"(?i)\bNF-?E\b\s*\d+", texto):
                log.info("Documento a Quitar: %s", texto)
                return
    except Exception:
        pass


# ============================================================
# VÁRIAS NOTAS NO MESMO LOTE
# ============================================================

def _aguardar_janela_sumir(janela, timeout=15):
    inicio = time.monotonic()
    while time.monotonic() - inicio < timeout:
        try:
            if not janela.is_visible():
                return True
        except Exception:
            return True
        time.sleep(0.5)
    return False


def tratar_telas_adiantamento(
    data_emissao=None,
    dados_banco=None,
    timeout=TEMPO_ESPERA_JANELA,
    max_telas=50
):
    """
    Trata TODAS as telas de adiantamento do lote, uma por nota.

    Quando o lote gera várias notas (ex.: dois pedidos do mesmo cliente
    com valores diferentes), o Probus abre uma "Seleção de Adiantamento"
    para cada nota. Cada tela é avaliada sozinha: só é usado o
    adiantamento com valor exatamente igual ao daquela nota.

    O laço termina quando o Probus mostra "Faturamento concluído!" ou
    quando nenhuma nova tela aparece dentro do tempo limite.

    Returns:
        Quantidade de adiantamentos utilizados.
    """
    utilizados = 0

    for numero in range(1, max_telas + 1):
        log.info("---- Tela de adiantamento nº %s do lote ----", numero)

        resultado = tratar_tela_adiantamento(
            timeout=timeout,
            data_emissao=data_emissao,
            dados_banco=dados_banco
        )

        if _ESTADO["motivo"] != "tratada":
            break

        if resultado:
            utilizados += 1

        # Só procura a próxima depois que a atual sumir; evita tratar
        # a mesma tela duas vezes.
        if not _aguardar_janela_sumir(_ESTADO["janela"]):
            log.error(
                "A tela de adiantamento nº %s não fechou. Interrompendo "
                "o tratamento de adiantamentos deste lote.", numero
            )
            break
    else:
        log.error(
            "Limite de %s telas de adiantamento atingido.", max_telas
        )

    log.info(
        "Adiantamentos utilizados neste lote: %s", utilizados
    )
    return utilizados


# ============================================================
# FUNÇÃO PRINCIPAL - TRATAR TELA DE ADIANTAMENTO
# ============================================================

def tratar_tela_adiantamento(
    timeout=TEMPO_ESPERA_JANELA,
    data_emissao=None,
    dados_banco=None
):
    """
    Localiza e trata a janela de seleção de adiantamento.

    Args:
        timeout: segundos aguardando a janela aparecer.
        data_emissao: date, datetime ou texto DD/MM/AAAA.
                      Se omitida, utiliza date.today().
        dados_banco: adiantamentos vindos do banco (consulta_banco.py)
                     para a validação lado a lado. Opcional.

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
    _ESTADO["motivo"] = "ausente"
    _ESTADO["janela"] = None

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

        if _faturamento_ja_concluiu(desktop):
            _ESTADO["motivo"] = "concluido"
            log.info(
                "O Probus concluiu o faturamento; não há (mais) tela de "
                "adiantamento."
            )
            if dados_banco:
                log.warning(
                    "VALIDAÇÃO TELA x BANCO: o banco indicava %s "
                    "adiantamento(s), mas a tela não apareceu.",
                    len(dados_banco)
                )
            return False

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

    _ESTADO["motivo"] = "tratada"
    _ESTADO["janela"] = janela

    log.info(
        "Janela Seleção de Adiantamento localizada. Título=%r | HWND=%s",
        _texto_janela(janela),
        janela.handle
    )
    _registrar_documento_a_quitar(janela)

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
        # COMPARAR COM O BANCO (SOMENTE LOG NESTA FASE)
        # ----------------------------------------------------

        try:
            _comparar_com_banco(linhas, dados_banco)
        except Exception:
            log.exception("Falha na comparação tela x banco (ignorada).")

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

        return _utilizar_linha(janela, escolhida, data_base, linhas)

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
