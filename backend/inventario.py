from datetime import datetime
from decimal import Decimal
import json
from pathlib import Path
import re
import unicodedata
from urllib.parse import quote

from fastapi import APIRouter, Depends, HTTPException
from fastapi.responses import Response
from pydantic import BaseModel, Field
from sqlalchemy import select, func
from sqlalchemy.orm import Session

from backend.database import get_db
from backend.models import Inventario, InventarioPallet, InventarioCaixa
from backend.catalogo_produtos import CatalogoIndisponivel, descricao_produto
from backend.coletor_service import normalizar_codigo, interpretar_etiqueta, _encontrar_caixa

router = APIRouter(prefix="/api/inventarios", tags=["Inventário"])
ENDERECOS = json.loads((Path(__file__).parent / "data" / "enderecos_inventario.json").read_text(encoding="utf-8"))


class InventarioPayload(BaseModel):
    operador_nome: str = Field(min_length=1, max_length=120)
    peso_padrao: bool = False


class PalletPayload(BaseModel):
    unitizador: str = Field(min_length=1, max_length=120)


class EnderecoPayload(BaseModel):
    codigo: str = Field(min_length=1, max_length=120)


class LeituraPayload(BaseModel):
    coletor_nome: str | None = Field(default=None, max_length=120)
    leitura_id: str | None = Field(default=None, min_length=1, max_length=80)
    codigo: str = Field(min_length=1, max_length=512)
    descricao: str | None = Field(default=None, max_length=500)
    validade: str | None = None
    peso_kg: Decimal | None = Field(default=None, gt=0, max_digits=12, decimal_places=3)
    # O código da etiqueta só traz produto, peso e validade: caixas iguais têm o mesmo código.
    # Uma repetição só é gravada quando o operador confirma que é outra caixa.
    confirmar_repetida: bool = False


def obter_inventario(db, inventario_id, aberto=False):
    row = db.scalar(select(Inventario).where(Inventario.id == inventario_id).with_for_update())
    if row is None:
        raise HTTPException(404, "Inventário não encontrado.")
    if aberto and row.status != "aberto":
        raise HTTPException(409, "Este inventário está encerrado.")
    return row


def obter_pallet(db, inventario_id, pallet_id):
    row = db.get(InventarioPallet, pallet_id)
    if row is None or row.inventario_id != inventario_id:
        raise HTTPException(404, "Pallet não pertence a este inventário.")
    if row.status != "aberto":
        raise HTTPException(409, "Este pallet está encerrado.")
    return row


def campos(row):
    return {column.name: getattr(row, column.name) for column in row.__table__.columns}


def produtos_por_inventario(db: Session, inventario_id: int | None = None) -> dict:
    consulta = select(
        InventarioCaixa.inventario_id, InventarioCaixa.codigo, InventarioCaixa.descricao
    ).group_by(
        InventarioCaixa.inventario_id, InventarioCaixa.codigo, InventarioCaixa.descricao
    ).order_by(func.min(InventarioCaixa.id))
    if inventario_id is not None:
        consulta = consulta.where(InventarioCaixa.inventario_id == inventario_id)
    produtos = {}
    for id_, etiqueta, descricao in db.execute(consulta):
        codigo = interpretar_etiqueta(etiqueta)["produto_codigo"]
        chave = (codigo, None if codigo else descricao.strip().casefold())
        produtos.setdefault(id_, {}).setdefault(chave, {"codigo": codigo, "descricao": descricao})
    return {id_: list(itens.values()) for id_, itens in produtos.items()}


def nome_planilha(inventario_id: int, produtos: list[dict]) -> str:
    nome = f"inventario_{inventario_id}"
    for indice, produto in enumerate(produtos):
        descricao = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", produto["descricao"]).strip(" .")
        identificacao = " - ".join(filter(None, [produto["codigo"], descricao]))
        restante = len(produtos) - indice - 1
        sufixo = f" +{restante} produtos" if restante else ""
        disponivel = 180 - len((nome + sufixo + " - .xlsx").encode("utf-8"))
        if len(identificacao.encode("utf-8")) > disponivel:
            if indice == 0:
                nome += " - " + identificacao.encode("utf-8")[:disponivel].decode("utf-8", errors="ignore").rstrip(" .")
                nome += sufixo
            else:
                nome += f" +{restante + 1} produtos"
            break
        nome += " - " + identificacao
    return nome + ".xlsx"


@router.get("")
def listar(db: Session = Depends(get_db)):
    produtos = produtos_por_inventario(db)
    return [{**campos(row), "produtos": produtos.get(row.id, [])}
            for row in db.scalars(select(Inventario).order_by(Inventario.id.desc()))]


@router.post("")
def criar(payload: InventarioPayload, db: Session = Depends(get_db)):
    operador_nome = payload.operador_nome.strip()
    if not operador_nome:
        raise HTTPException(422, "Informe o nome do operador do inventário.")
    row = Inventario(operador_nome=operador_nome, peso_padrao=payload.peso_padrao)
    db.add(row)
    db.commit()
    return {**campos(row), "produtos": []}


@router.get("/resumos")
def resumos(db: Session = Depends(get_db)):
    pallets = select(
        InventarioPallet.inventario_id.label("inventario_id"),
        func.count(InventarioPallet.id).label("total_pallets"),
    ).group_by(InventarioPallet.inventario_id).subquery()
    caixas = select(
        InventarioCaixa.inventario_id.label("inventario_id"),
        func.count(InventarioCaixa.id).label("total_caixas"),
        func.sum(InventarioCaixa.peso_kg).label("peso_total_kg"),
    ).group_by(InventarioCaixa.inventario_id).subquery()
    rows = db.execute(select(
        Inventario,
        func.coalesce(pallets.c.total_pallets, 0),
        func.coalesce(caixas.c.total_caixas, 0),
        func.coalesce(caixas.c.peso_total_kg, 0),
    ).outerjoin(pallets, pallets.c.inventario_id == Inventario.id)
      .outerjoin(caixas, caixas.c.inventario_id == Inventario.id)
      .order_by(Inventario.id.desc())).all()
    produtos = produtos_por_inventario(db)
    return [{**campos(row), "total_pallets": np, "total_caixas": nc, "peso_total_kg": peso, "produtos": produtos.get(row.id, [])}
            for row, np, nc, peso in rows]


@router.get("/{inventario_id}")
def detalhe(inventario_id: int, db: Session = Depends(get_db)):
    row = db.get(Inventario, inventario_id)
    if row is None:
        raise HTTPException(404, "Inventário não encontrado.")
    pallets = db.scalars(select(InventarioPallet).where(InventarioPallet.inventario_id == inventario_id).order_by(InventarioPallet.id)).all()
    caixas = db.scalars(select(InventarioCaixa).where(InventarioCaixa.inventario_id == inventario_id).order_by(InventarioCaixa.id.desc())).all()
    produtos = produtos_por_inventario(db, inventario_id)
    return {**campos(row), "produtos": produtos.get(inventario_id, []), "pallets": [{**campos(p), "caixas": [campos(c) for c in caixas if c.pallet_id == p.id]} for p in pallets]}


@router.get("/{inventario_id}/exportar")
def exportar(inventario_id: int, db: Session = Depends(get_db)):
    from backend.inventario_excel import gerar_planilha

    # Mesmo bloqueio das gravações para capturar um retrato consistente.
    obter_inventario(db, inventario_id)
    dados = detalhe(inventario_id, db)
    db.commit()
    nome = nome_planilha(inventario_id, dados["produtos"])
    nome_ascii = unicodedata.normalize("NFD", nome).encode("ascii", errors="ignore").decode("ascii")
    return Response(
        content=gerar_planilha(dados),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{nome_ascii}"; filename*=UTF-8\'\'{quote(nome, safe="")}',
            "Cache-Control": "no-store",
        },
    )


@router.delete("/{inventario_id}")
def apagar(inventario_id: int, db: Session = Depends(get_db)):
    # O bloqueio impede que uma leitura em andamento grave caixas no inventário apagado.
    row = obter_inventario(db, inventario_id)
    caixas = db.query(InventarioCaixa).filter(InventarioCaixa.inventario_id == inventario_id).delete(synchronize_session=False)
    pallets = db.query(InventarioPallet).filter(InventarioPallet.inventario_id == inventario_id).delete(synchronize_session=False)
    db.delete(row)
    db.commit()
    return {"ok": True, "id": inventario_id, "pallets_apagados": pallets, "caixas_apagadas": caixas}


@router.post("/{inventario_id}/encerrar")
def encerrar(inventario_id: int, db: Session = Depends(get_db)):
    row = obter_inventario(db, inventario_id, True)
    if db.scalar(select(InventarioPallet.id).where(InventarioPallet.inventario_id == inventario_id, InventarioPallet.status == "aberto")):
        raise HTTPException(409, "Encerre os pallets abertos antes de encerrar o inventário.")
    row.status, row.fim = "encerrado", datetime.now()
    db.commit()
    return campos(row)


@router.post("/{inventario_id}/reabrir")
def reabrir(inventario_id: int, db: Session = Depends(get_db)):
    row = obter_inventario(db, inventario_id)
    if row.status == "aberto":
        raise HTTPException(409, "Este inventário já está aberto.")
    # Os pallets continuam encerrados: novas caixas entram em um novo pallet (unitizador e endereço).
    row.status, row.fim = "aberto", None
    db.commit()
    return campos(row)


@router.post("/{inventario_id}/pallets")
def criar_pallet(inventario_id: int, payload: PalletPayload, db: Session = Depends(get_db)):
    obter_inventario(db, inventario_id, True)
    unitizador = payload.unitizador.strip()
    if not unitizador:
        raise HTTPException(422, "Bipe o unitizador do pallet.")
    row = InventarioPallet(inventario_id=inventario_id, unitizador=unitizador)
    db.add(row)
    db.commit()
    return campos(row)


@router.post("/{inventario_id}/pallets/{pallet_id}/endereco")
def identificar_endereco(inventario_id: int, pallet_id: int, payload: EnderecoPayload, db: Session = Depends(get_db)):
    obter_inventario(db, inventario_id, True)
    row = obter_pallet(db, inventario_id, pallet_id)
    codigo = payload.codigo.strip()
    endereco = ENDERECOS.get(codigo)
    if endereco is None:
        raise HTTPException(422, "Código de endereço não encontrado na planilha cadastrada. Confira a etiqueta e bipe novamente.")
    if row.endereco_codigo and row.endereco_codigo != codigo:
        raise HTTPException(409, "Este pallet já possui endereço. Bipe um unitizador para criar outro pallet.")
    row.endereco_codigo, row.endereco = codigo, endereco
    db.commit()
    return campos(row)


@router.post("/{inventario_id}/pallets/{pallet_id}/encerrar")
def encerrar_pallet(inventario_id: int, pallet_id: int, db: Session = Depends(get_db)):
    obter_inventario(db, inventario_id, True)
    row = obter_pallet(db, inventario_id, pallet_id)
    row.status, row.fim = "encerrado", datetime.now()
    db.commit()
    return campos(row)


@router.post("/{inventario_id}/pallets/{pallet_id}/caixas")
def adicionar(inventario_id: int, pallet_id: int, payload: LeituraPayload, db: Session = Depends(get_db)):
    inventario = obter_inventario(db, inventario_id, True)
    pallet = obter_pallet(db, inventario_id, pallet_id)
    if not pallet.unitizador or not pallet.endereco_codigo:
        raise HTTPException(409, "Bipe o unitizador e o endereço antes de registrar caixas.")
    codigo = normalizar_codigo(payload.codigo)
    if not codigo:
        raise HTTPException(422, "Leia o código da caixa.")
    if payload.leitura_id:
        existente = db.scalar(select(InventarioCaixa).where(InventarioCaixa.inventario_id == inventario_id, InventarioCaixa.leitura_id == payload.leitura_id))
        if existente:
            if existente.codigo != codigo or existente.pallet_id != pallet_id:
                raise HTTPException(409, "Identificador de leitura já utilizado para outra caixa.")
            return campos(existente)
    # No inventário de peso padrão caixas iguais têm a mesma etiqueta: não há o que confirmar.
    if not payload.confirmar_repetida and not inventario.peso_padrao:
        anteriores = db.scalars(select(InventarioCaixa).where(InventarioCaixa.inventario_id == inventario_id, InventarioCaixa.codigo == codigo).order_by(InventarioCaixa.id)).all()
        if anteriores:
            ultima = anteriores[-1]
            vezes = "1 vez" if len(anteriores) == 1 else f"{len(anteriores)} vezes"
            raise HTTPException(409, {
                "tipo": "codigo_repetido",
                "mensagem": f"Etiqueta já registrada {vezes} neste inventário (última: caixa #{ultima.id}, pallet {ultima.pallet_id}, às {ultima.data_hora:%H:%M:%S}). Confirme se é outra caixa com o mesmo peso.",
                "caixas": [{"id": c.id, "pallet_id": c.pallet_id, "data_hora": c.data_hora.isoformat()} for c in anteriores],
            })
    caixa = _encontrar_caixa(db, payload.codigo, codigo)
    dados = interpretar_etiqueta(codigo)
    descricao = (payload.descricao or '').strip()
    if not descricao:
        try:
            descricao = descricao_produto(dados['produto_codigo']) or (caixa.descricao if caixa else '')
        except CatalogoIndisponivel:
            descricao = caixa.descricao if caixa else ''
            if not descricao:
                raise HTTPException(503, "Não foi possível ler a planilha de produtos (produtos.xlsx). Confira o arquivo no servidor e tente novamente.")
        descricao = descricao.strip()
    peso = payload.peso_kg or (caixa.peso_kg if caixa else None) or dados['peso_lido_kg']
    validade = payload.validade or (caixa.validade if caixa else None) or dados['validade_lida']
    try:
        data = datetime.strptime(validade or '', '%Y-%m-%d' if '-' in (validade or '') else '%d/%m/%Y')
        validade = data.strftime('%d/%m/%Y')
    except ValueError:
        validade = None
    faltando = []
    if not descricao:
        produto = dados['produto_codigo']
        faltando.append(f"nome (produto {produto} não está na planilha de produtos)" if produto else "nome")
    if not validade:
        faltando.append("validade")
    if peso is None or not peso.is_finite() or peso <= 0 or peso >= Decimal('1000000000'):
        faltando.append("peso")
    if faltando:
        raise HTTPException(422, f"Não foi possível identificar: {', '.join(faltando)}. Complete os dados da caixa e tente novamente.")
    row = InventarioCaixa(inventario_id=inventario_id, pallet_id=pallet_id, codigo=codigo, leitura_id=payload.leitura_id, coletor_nome=payload.coletor_nome, descricao=descricao, validade=validade, peso_kg=peso)
    db.add(row)
    db.commit()
    return campos(row)
