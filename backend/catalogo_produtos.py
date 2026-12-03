"""Cadastro de produtos lido da planilha produtos.xlsx (colunas CODPROD e DESCRICAO).

A planilha é relida automaticamente quando o arquivo muda. Se a nova versão não puder
ser lida (arquivo sendo salvo, apagado ou inválido), a última versão válida continua em uso.
"""
from __future__ import annotations

from io import BytesIO
import logging
from pathlib import Path
from threading import Lock

from openpyxl import load_workbook

from config import BASE

logger = logging.getLogger("uvicorn.error")

ARQUIVO_PRODUTOS = BASE / "produtos.xlsx"


class CatalogoIndisponivel(Exception):
    pass


_lock = Lock()
_catalogo: dict[str, str] | None = None
_assinatura: tuple | None = None
_ultimo_erro: tuple | None = None


def _normalizar_codigo_produto(value) -> str:
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    texto = str(value if value is not None else "").strip()
    return texto.lstrip("0") if texto.isdigit() else ""


def ler_planilha_produtos(arquivo: Path) -> dict[str, str]:
    # Lê tudo para a memória para não manter o arquivo aberto e bloquear o Excel.
    workbook = load_workbook(BytesIO(arquivo.read_bytes()), data_only=True, read_only=True)
    linhas = workbook.worksheets[0].iter_rows(values_only=True)
    cabecalho = [str(valor or "").strip().upper() for valor in next(linhas, ())]
    if "CODPROD" not in cabecalho or "DESCRICAO" not in cabecalho:
        raise ValueError("a primeira aba precisa ter as colunas CODPROD e DESCRICAO")
    coluna_codigo, coluna_descricao = cabecalho.index("CODPROD"), cabecalho.index("DESCRICAO")

    produtos: dict[str, str] = {}
    for linha in linhas:
        if len(linha) <= max(coluna_codigo, coluna_descricao):
            continue
        codigo = _normalizar_codigo_produto(linha[coluna_codigo])
        descricao = str(linha[coluna_descricao] or "").strip()
        if not codigo or not descricao:
            continue
        if produtos.setdefault(codigo, descricao) != descricao:
            logger.warning("Produto %s repetido em %s; mantida a primeira descrição.", codigo, arquivo.name)
    if not produtos:
        raise ValueError("nenhum produto encontrado")
    return produtos


def carregar_catalogo() -> dict[str, str]:
    global _catalogo, _assinatura, _ultimo_erro
    with _lock:
        assinatura = None
        try:
            info = ARQUIVO_PRODUTOS.stat()
            assinatura = (str(ARQUIVO_PRODUTOS), info.st_mtime_ns, info.st_size)
            if _catalogo is not None and assinatura == _assinatura:
                return _catalogo
            produtos = ler_planilha_produtos(ARQUIVO_PRODUTOS)
        except Exception as erro:  # openpyxl levanta tipos variados para arquivos inválidos
            # Registra cada falha uma vez, e não a cada leitura.
            if _ultimo_erro != (assinatura, str(erro)):
                _ultimo_erro = (assinatura, str(erro))
                logger.error("Falha ao ler %s: %s", ARQUIVO_PRODUTOS, erro)
            if _catalogo is not None:
                return _catalogo
            raise CatalogoIndisponivel(str(erro)) from erro
        _catalogo, _assinatura, _ultimo_erro = produtos, assinatura, None
        logger.info("Planilha de produtos carregada: %s produtos.", len(produtos))
        return _catalogo


def descricao_produto(codigo: str | None) -> str | None:
    if not codigo:
        return None
    return carregar_catalogo().get(codigo)
