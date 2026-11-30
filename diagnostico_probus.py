
import time
import ctypes
import pyautogui
import win32gui
import win32process

from ctypes import wintypes
from pywinauto import Desktop


class GUITHREADINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("flags", wintypes.DWORD),
        ("hwndActive", wintypes.HWND),
        ("hwndFocus", wintypes.HWND),
        ("hwndCapture", wintypes.HWND),
        ("hwndMenuOwner", wintypes.HWND),
        ("hwndMoveSize", wintypes.HWND),
        ("hwndCaret", wintypes.HWND),
        ("rcCaret", wintypes.RECT),
    ]


janela = Desktop(backend="uia").window(
    title="Emissão em Lote de Notas Fiscais a partir de Pedidos de Venda"
)

janela.set_focus()
time.sleep(1)

ret = janela.rectangle()

# Coordenada confirmada do campo Id Pedido
x = ret.left + 680
y = ret.top + 75

print(f"Clicando no Id Pedido: X={x}, Y={y}")

pyautogui.click(x, y)
time.sleep(1)

# Consulta o controle que recebeu o foco
hwnd_janela = win32gui.GetForegroundWindow()

thread_id, processo_id = win32process.GetWindowThreadProcessId(
    hwnd_janela
)

info = GUITHREADINFO()
info.cbSize = ctypes.sizeof(GUITHREADINFO)

resultado = ctypes.windll.user32.GetGUIThreadInfo(
    thread_id,
    ctypes.byref(info)
)

print("\n===== DIAGNOSTICO DO FOCO =====")

if resultado and info.hwndFocus:
    hwnd = info.hwndFocus

    print("Handle:", hwnd)
    print("Classe:", win32gui.GetClassName(hwnd))
    print("Texto:", win32gui.GetWindowText(hwnd))
    print("Retângulo:", win32gui.GetWindowRect(hwnd))

else:
    print("Não foi possível identificar o controle focado.")

print("===============================")
