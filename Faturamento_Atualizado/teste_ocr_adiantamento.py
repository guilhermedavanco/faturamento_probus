
# -*- coding: utf-8 -*-

import logging
import time
from pathlib import Path

import pyautogui
from pywinauto import Desktop

import adiantamento as ad

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)

PASTA_TESTE = Path(
    r"C:\Users\User\Desktop\Teste_OCR_Adiantamento"
)

PASTA_TESTE.mkdir(
    parents=True,
    exist_ok=True
)


def testar_ocr():

    print("\n" + "=" * 60)
    print("TESTE DE LEITURA OCR - ADIANTAMENTO")
    print("=" * 60)

    desktop = Desktop(backend="win32")

    print("\nProcurando janela do Probus...")

    encontradas = desktop.windows(
        title_re=ad.TITULO_ADIANTAMENTO,
        visible_only=True
    )

    if not encontradas:

        print("\nERRO: janela Seleção de Adiantamento não encontrada.")

        print("Abra a tela no Probus e execute novamente.")

        return

    janela = encontradas[0]

    janela.set_focus()

    time.sleep(1)

    print("\nJanela localizada!")

    # --------------------------------------------------------
    # VALOR DO DOCUMENTO
    # --------------------------------------------------------

    print("\n" + "-" * 60)
    print("VALOR DO DOCUMENTO")
    print("-" * 60)

    imagem = ad._capturar_regiao(
        janela,
        ad.REGIAO_VALOR_DOCUMENTO
    )

    imagem.save(
        PASTA_TESTE / "valor_documento.png"
    )

    texto = ad._ocr(
        imagem,
        whitelist="0123456789.,"
    )

    valor = ad._converter_valor(texto)

    print("OCR identificado:", repr(texto))
    print("Valor convertido:", valor)

    # --------------------------------------------------------
    # LINHAS DA GRADE
    # --------------------------------------------------------

    print("\n" + "-" * 60)
    print("LINHAS DA GRADE")
    print("-" * 60)

    linhas = ad._ler_linhas_visiveis(janela)

    if not linhas:

        print("Nenhuma linha com conteúdo identificada.")

    for linha in linhas:

        print(
            f"\nLinha visual: {linha['indice_visual']}"
        )

        print(
            "OCR da data:",
            repr(linha["ocr_data"])
        )

        print(
            "Data convertida:",
            linha["data"]
        )

        print(
            "OCR do valor:",
            repr(linha["ocr_valor"])
        )

        print(
            "Valor convertido:",
            linha["valor"]
        )

        print(
            "Centro vertical:",
            linha["y_centro"]
        )

        # Salva as duas regiões para inspeção.
        y1 = round(
            linha["y_centro"] - ad.ALTURA_LINHA / 2
        )

        y2 = round(
            linha["y_centro"] + ad.ALTURA_LINHA / 2
        )

        imagem_data = ad._capturar_regiao(
            janela,
            (
                ad.X_DATA[0],
                y1,
                ad.X_DATA[1],
                y2
            )
        )

        imagem_valor = ad._capturar_regiao(
            janela,
            (
                ad.X_VALOR_RECEBIDO[0],
                y1,
                ad.X_VALOR_RECEBIDO[1],
                y2
            )
        )

        imagem_data.save(
            PASTA_TESTE /
            f"linha_{linha['indice_visual']}_data.png"
        )

        imagem_valor.save(
            PASTA_TESTE /
            f"linha_{linha['indice_visual']}_valor.png"
        )

    print("\n" + "=" * 60)
    print("TESTE FINALIZADO")
    print("=" * 60)

    print("\nImagens salvas em:")
    print(PASTA_TESTE)

    print("\nNenhum botão do Probus foi clicado.")


if __name__ == "__main__":

    testar_ocr()
