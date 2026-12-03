from __future__ import annotations

from datetime import datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
import base64
import re
import uuid

from openpyxl import load_workbook
from sqlalchemy import select
from sqlalchemy.orm import Session

from backend.coletor_service import interpretar_etiqueta
from backend.models import Caixa, ConciliacaoEstoque, EstoqueAgregado


def decimal_kg(value) -> Decimal:
    if value is None or value == "":
        return Decimal("0.000")
    try:
        return Decimal(str(value).replace(",", ".")).quantize(Decimal("0.001"))
    except (InvalidOperation, ValueError):
        return Decimal("0.000")


def formatar_validade(value) -> str | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")
    texto = str(value).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto[:10], fmt).strftime("%d/%m/%Y")
        except ValueError:
            pass
    return texto


def separar_produto(value) -> tuple[str, str]:
    texto = str(value or "").strip()
    match = re.match(r"^\s*(?P<codigo>\d+)\s*-\s*(?P<descricao>.+)$", texto)
    if not match:
        return "", texto
    return match.group("codigo").lstrip("0") or "0", match.group("descricao").strip()


def calcular_conciliacao(db: Session, novos_registros: list[dict]) -> tuple[str | None, list[dict]]:
    """Compara o saldo fisico da nova planilha com o esperado pelo PesoCtrl.

    Esperado = fisico da importacao anterior + caixas recebidas desde entao
    - peso conferido na saida. Retorna apenas as linhas divergentes.
    """
    ativos = db.scalars(select(EstoqueAgregado).where(EstoqueAgregado.status == "ativo")).all()
    if not ativos:
        return None, []

    anterior_id = max(ativos, key=lambda row: (row.importado_em, row.id)).importacao_id
    desde = min(row.importado_em for row in ativos)
    zero = Decimal("0.000")
    linhas: dict[tuple[str, str | None], dict] = {}

    def linha(codigo: str, descricao: str | None, validade: str | None) -> dict:
        item = linhas.setdefault(
            (codigo, validade or None),
            {
                "produto_codigo": codigo,
                "produto_descricao": descricao,
                "validade": validade or None,
                "anterior_kg": zero,
                "recebido_kg": zero,
                "conferido_kg": zero,
                "wms_kg": zero,
            },
        )
        if descricao and not item["produto_descricao"]:
            item["produto_descricao"] = descricao
        return item

    conhecidos: set[str] = set()
    por_descricao: dict[str, str] = {}
    for codigo, descricao in [(row.produto_codigo, row.produto_descricao) for row in ativos] + [
        (registro["produto_codigo"], registro["produto_descricao"]) for registro in novos_registros
    ]:
        conhecidos.add(codigo)
        por_descricao.setdefault((descricao or "").strip().upper(), codigo)

    for row in ativos:
        item = linha(row.produto_codigo, row.produto_descricao, row.validade)
        item["anterior_kg"] += row.saldo_fisico_kg
        item["conferido_kg"] += row.saldo_disponivel_inicial_kg - row.saldo_disponivel_atual_kg

    caixas = db.execute(
        select(Caixa.descricao, Caixa.codigo_barras_original, Caixa.validade, Caixa.status, Caixa.peso_kg).where(
            Caixa.data_hora >= desde,
            Caixa.status.in_(["em_estoque", "baixada_wms"]),
        )
    ).all()
    for caixa in caixas:
        # A etiqueta impressa nem sempre traz o codigo do produto na descricao.
        codigo, descricao = separar_produto(caixa.descricao)
        if not codigo and caixa.codigo_barras_original:
            lido = interpretar_etiqueta(caixa.codigo_barras_original)["produto_codigo"]
            codigo = lido if lido in conhecidos else ""
        if not codigo:
            codigo = por_descricao.get(descricao.upper(), "")
        peso = caixa.peso_kg or zero
        item = linha(codigo, descricao, formatar_validade(caixa.validade))
        item["recebido_kg"] += peso
        if caixa.status == "baixada_wms":
            item["conferido_kg"] += peso

    for registro in novos_registros:
        item = linha(registro["produto_codigo"], registro["produto_descricao"], registro["validade"])
        item["wms_kg"] += registro["saldo_fisico_kg"]

    divergencias = []
    for item in linhas.values():
        item["esperado_kg"] = item["anterior_kg"] + item["recebido_kg"] - item["conferido_kg"]
        item["diferenca_kg"] = item["wms_kg"] - item["esperado_kg"]
        if item["diferenca_kg"] != 0:
            divergencias.append(item)
    return anterior_id, divergencias


def importar_estoque_xlsx(db: Session, arquivo_base64: str, nome_arquivo: str | None = None) -> dict:
    conteudo = base64.b64decode(arquivo_base64)
    workbook = load_workbook(BytesIO(conteudo), data_only=True, read_only=True)
    worksheet = workbook[workbook.sheetnames[0]]

    linhas = list(worksheet.iter_rows(values_only=True))
    if not linhas:
        return {"ok": False, "erro": "planilha vazia"}

    importacao_id = datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6].upper()
    agora = datetime.now()
    total = 0
    ignoradas = 0
    novos_registros = []

    for row in linhas[1:]:
        if not row or not row[2]:
            ignoradas += 1
            continue

        codigo, descricao = separar_produto(row[2])
        saldo_disponivel = decimal_kg(row[8] if len(row) > 8 else None)
        saldo_fisico = decimal_kg(row[6] if len(row) > 6 else None)
        # Saldo totalmente reservado nao recebe baixa, mas entra na conciliacao.
        if not codigo or (saldo_disponivel <= 0 and saldo_fisico <= 0):
            ignoradas += 1
            continue

        novos_registros.append(
            {
                "importacao_id": importacao_id,
                "arquivo_origem": nome_arquivo,
                "importado_em": agora,
                "deposito": str(row[0]).strip() if len(row) > 0 and row[0] is not None else None,
                "endereco": str(row[1]).strip() if len(row) > 1 and row[1] is not None else None,
                "produto_codigo": codigo,
                "produto_descricao": descricao,
                "unitizador": str(row[3]).strip() if len(row) > 3 and row[3] is not None else None,
                "condicao": str(row[4]).strip() if len(row) > 4 and row[4] is not None else None,
                "situacao": str(row[5]).strip() if len(row) > 5 and row[5] is not None else None,
                "saldo_fisico_kg": saldo_fisico,
                "saldo_reservado_kg": decimal_kg(row[7] if len(row) > 7 else None),
                "saldo_disponivel_inicial_kg": saldo_disponivel,
                "saldo_disponivel_atual_kg": saldo_disponivel,
                "bloqueado_movimentacao_kg": decimal_kg(row[9] if len(row) > 9 else None),
                "validade": formatar_validade(row[10] if len(row) > 10 else None),
                "lote": str(row[11]).strip() if len(row) > 11 and row[11] is not None else None,
            }
        )
        total += 1

    if not novos_registros:
        return {"ok": False, "erro": "nenhuma linha valida encontrada na planilha", "linhas_ignoradas": ignoradas}

    anterior_id, divergencias = calcular_conciliacao(db, novos_registros)
    db.add_all(
        ConciliacaoEstoque(importacao_id=importacao_id, importacao_anterior_id=anterior_id, criado_em=agora, **item)
        for item in divergencias
    )

    agregados_substituidos = (
        db.query(EstoqueAgregado)
        .filter(EstoqueAgregado.status == "ativo")
        .update({"status": "substituido"}, synchronize_session=False)
    )
    caixas_substituidas = (
        db.query(Caixa)
        .filter(Caixa.status == "em_estoque")
        .update({"status": "substituido_wms"}, synchronize_session=False)
    )
    db.add_all(EstoqueAgregado(**registro) for registro in novos_registros)
    db.commit()
    return {
        "ok": True,
        "importacao_id": importacao_id,
        "linhas_importadas": total,
        "linhas_ignoradas": ignoradas,
        "estoques_substituidos": int(agregados_substituidos or 0),
        "caixas_substituidas": int(caixas_substituidas or 0),
        "conciliacao": None if anterior_id is None else {
            "importacao_anterior_id": anterior_id,
            "divergencias": len(divergencias),
            "falta_kg": float(-sum(d["diferenca_kg"] for d in divergencias if d["diferenca_kg"] < 0)),
            "sobra_kg": float(sum(d["diferenca_kg"] for d in divergencias if d["diferenca_kg"] > 0)),
        },
    }


def ultima_importacao_id(db: Session) -> str | None:
    return db.scalar(
        select(EstoqueAgregado.importacao_id)
        .where(EstoqueAgregado.status == "ativo")
        .order_by(EstoqueAgregado.importado_em.desc(), EstoqueAgregado.id.desc())
        .limit(1)
    )
