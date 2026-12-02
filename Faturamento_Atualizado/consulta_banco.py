# -*- coding: utf-8 -*-
"""
Consulta de adiantamentos direto no banco Oracle (schema WONDER).

FASE 1 (atual): o resultado serve apenas para comparar com o que o OCR
leu na tela "Seleção de Adiantamento". A decisão continua pela tela.

Enquanto o SQL tiver marcadores <...>, a consulta fica desligada e a
automação segue exatamente como antes.

Configuração (variáveis de ambiente do Windows, nunca senha no código):
    WONDER_DB_USER      usuário do Oracle
    WONDER_DB_PASSWORD  senha
    WONDER_DB_DSN       servidor:porta/servico  (ex.: 10.0.0.5:1521/PROBUS)

Instalação: pip install oracledb
"""

import logging
import os
from datetime import date, datetime
from decimal import Decimal

try:
    import oracledb
except ImportError:
    oracledb = None


log = logging.getLogger("Faturamento")

DB_USUARIO = os.getenv("WONDER_DB_USER", "")
DB_SENHA = os.getenv("WONDER_DB_PASSWORD", "")
DB_DSN = os.getenv("WONDER_DB_DSN", "")

# ------------------------------------------------------------
# SQL: troque os marcadores <...> pelos nomes reais encontrados
# na investigação (V$SQL ou busca por %ADIANT%).
# Deve devolver UMA linha por adiantamento em aberto dos clientes
# dos pedidos informados, com as colunas DATA_RECEB e VALOR_RECEB
# (as mesmas "Data" e "Val. Receb." da tela).
# ------------------------------------------------------------
SQL_ADIANTAMENTOS = """
SELECT A.<DATA_RECEBIMENTO> AS DATA_RECEB,
       A.<VALOR_RECEBIDO>   AS VALOR_RECEB
FROM WONDER.<TABELA_ADIANTAMENTOS> A
JOIN WONDER.<TABELA_PEDIDOS> P
  ON P.<COD_CLIENTE_PEDIDO> = A.<COD_CLIENTE_ADIANT>
WHERE P.<ID_PEDIDO> IN ({binds})
  AND NVL(A.<SALDO>, 0) > 0
"""


def _consulta_configurada():
    if "<" in SQL_ADIANTAMENTOS:
        log.info(
            "Consulta de adiantamentos no banco ainda não configurada "
            "(SQL com marcadores). Validação tela x banco desligada."
        )
        return False

    if oracledb is None:
        log.warning(
            "Pacote oracledb não instalado (pip install oracledb). "
            "Validação tela x banco desligada."
        )
        return False

    if not (DB_USUARIO and DB_SENHA and DB_DSN):
        log.warning(
            "Variáveis WONDER_DB_USER / WONDER_DB_PASSWORD / "
            "WONDER_DB_DSN não definidas. Validação tela x banco desligada."
        )
        return False

    return True


def _para_data(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    return None


def _para_decimal(valor):
    if valor is None:
        return None
    return Decimal(str(valor)).quantize(Decimal("0.01"))


def buscar_adiantamentos_pedidos(ids_pedidos):
    """
    Retorna lista de {"data": date, "valor": Decimal} com os
    adiantamentos em aberto dos clientes dos pedidos informados.

    Retorna None (validação desligada) se a consulta não estiver
    configurada ou se o banco falhar; nunca interrompe o faturamento.
    """
    if not ids_pedidos or not _consulta_configurada():
        return None

    binds = ", ".join(f":p{i}" for i in range(len(ids_pedidos)))
    parametros = {f"p{i}": int(v) for i, v in enumerate(ids_pedidos)}
    sql = SQL_ADIANTAMENTOS.format(binds=binds)

    try:
        with oracledb.connect(
            user=DB_USUARIO, password=DB_SENHA, dsn=DB_DSN
        ) as conexao:
            with conexao.cursor() as cursor:
                cursor.execute(sql, parametros)
                registros = cursor.fetchall()
    except Exception:
        log.exception(
            "Falha ao consultar adiantamentos no banco. "
            "Validação tela x banco desligada nesta execução."
        )
        return None

    adiantamentos = []
    for data_receb, valor_receb in registros:
        adiantamentos.append({
            "data": _para_data(data_receb),
            "valor": _para_decimal(valor_receb),
        })

    log.info(
        "Banco: %s adiantamento(s) em aberto para os pedidos %s: %s",
        len(adiantamentos),
        ", ".join(str(v) for v in ids_pedidos),
        [
            (a["data"].strftime("%d/%m/%Y") if a["data"] else None,
             str(a["valor"]))
            for a in adiantamentos
        ]
    )
    return adiantamentos
