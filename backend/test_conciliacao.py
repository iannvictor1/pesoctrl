import base64
import unittest
from datetime import datetime
from decimal import Decimal
from io import BytesIO

from openpyxl import Workbook
from sqlalchemy import create_engine, select
from sqlalchemy.orm import Session
from sqlalchemy.pool import StaticPool

from backend.database import Base
from backend.estoque_agregado_service import importar_estoque_xlsx
from backend.models import Caixa, ConciliacaoEstoque, EstoqueAgregado, Pesagem


def planilha(linhas):
    wb = Workbook()
    ws = wb.active
    ws.append(['Deposito', 'Endereco', 'Produto', 'Unitizador', 'Condicao', 'Situacao',
               'Fisico', 'Reservado', 'Disponivel', 'Bloqueado', 'Validade', 'Lote'])
    for produto, fisico, disponivel, validade in linhas:
        ws.append(['D1', 'E1', produto, 'U1', None, None, fisico, fisico - disponivel, disponivel, 0, validade, 'L1'])
    buffer = BytesIO()
    wb.save(buffer)
    return base64.b64encode(buffer.getvalue()).decode()


class ConciliacaoTest(unittest.TestCase):
    def setUp(self):
        self.engine = create_engine('sqlite://', connect_args={'check_same_thread': False}, poolclass=StaticPool)
        Base.metadata.create_all(self.engine)
        self.db = Session(self.engine, expire_on_commit=False)

    def tearDown(self):
        self.db.close()
        self.engine.dispose()

    def importar(self, linhas):
        return importar_estoque_xlsx(self.db, planilha(linhas), 'estoque.xlsx')

    def divergencias(self, importacao_id):
        rows = self.db.scalars(select(ConciliacaoEstoque).where(ConciliacaoEstoque.importacao_id == importacao_id)).all()
        return {(r.produto_codigo, r.validade): r for r in rows}

    def receber_caixa(self, descricao, peso, validade, status='em_estoque', codigo_barras=None):
        pesagem = Pesagem(impressora_id='impressora_1', impressora_nome='Impressora 1', descricao=descricao)
        self.db.add(pesagem)
        self.db.flush()
        self.db.add(Caixa(codigo_caixa=f'CX-{pesagem.id}', pesagem_id=pesagem.id, sequencia=1, data_hora=datetime.now(),
                          impressora_id='impressora_1', impressora_nome='Impressora 1', descricao=descricao,
                          codigo_barras_original=codigo_barras, peso_kg=Decimal(peso), validade=validade, status=status))
        self.db.commit()

    def test_primeira_importacao_nao_gera_conciliacao(self):
        resultado = self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026')])
        self.assertTrue(resultado['ok'])
        self.assertIsNone(resultado['conciliacao'])
        self.assertEqual(self.divergencias(resultado['importacao_id']), {})

    def test_wms_igual_ao_esperado_nao_diverge(self):
        self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026')])
        agregado = self.db.scalar(select(EstoqueAgregado))
        agregado.saldo_disponivel_atual_kg -= Decimal('200')
        self.db.commit()
        self.receber_caixa('LAGARTO BOV', '25.000', '01/12/2026')
        resultado = self.importar([('100 - LAGARTO BOV', 825, 825, '01/12/2026')])
        self.assertEqual(resultado['conciliacao']['divergencias'], 0)

    def test_saida_no_wms_sem_conferencia(self):
        self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026'), ('200 - PATINHO BOV', 300, 300, '05/12/2026')])
        resultado = self.importar([('100 - LAGARTO BOV', 500, 500, '01/12/2026'), ('200 - PATINHO BOV', 300, 300, '05/12/2026')])
        self.assertEqual(resultado['conciliacao'], {
            'importacao_anterior_id': resultado['conciliacao']['importacao_anterior_id'],
            'divergencias': 1, 'falta_kg': 500.0, 'sobra_kg': 0.0,
        })
        linha = self.divergencias(resultado['importacao_id'])[('100', '01/12/2026')]
        self.assertEqual((linha.anterior_kg, linha.esperado_kg, linha.wms_kg, linha.diferenca_kg),
                         (Decimal('1000'), Decimal('1000'), Decimal('500'), Decimal('-500')))

    def test_conferencia_sem_baixa_no_wms_e_produto_que_sumiu(self):
        self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026'), ('200 - PATINHO BOV', 300, 300, '05/12/2026')])
        agregado = self.db.scalar(select(EstoqueAgregado).where(EstoqueAgregado.produto_codigo == '100'))
        agregado.saldo_disponivel_atual_kg -= Decimal('120')
        self.db.commit()
        resultado = self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026')])
        linhas = self.divergencias(resultado['importacao_id'])
        self.assertEqual(linhas[('100', '01/12/2026')].diferenca_kg, Decimal('120'))
        self.assertEqual(linhas[('200', '05/12/2026')].diferenca_kg, Decimal('-300'))

    def test_caixa_recebida_e_baixada_entra_no_esperado(self):
        self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026')])
        self.receber_caixa('LAGARTO BOV', '25.000', '01/12/2026')
        self.receber_caixa('LAGARTO BOV', '25.000', '1/12/2026', status='baixada_wms')
        self.receber_caixa('PRODUTO SEM CADASTRO', '10.000', '01/12/2026')
        resultado = self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026')])
        linhas = self.divergencias(resultado['importacao_id'])
        linha = linhas[('100', '01/12/2026')]
        self.assertEqual((linha.recebido_kg, linha.conferido_kg, linha.esperado_kg, linha.diferenca_kg),
                         (Decimal('50'), Decimal('25'), Decimal('1025'), Decimal('-25')))
        self.assertEqual(linhas[('', '01/12/2026')].produto_descricao, 'PRODUTO SEM CADASTRO')
        # Caixas ja absorvidas por uma importacao nao contam na seguinte.
        self.assertEqual(self.importar([('100 - LAGARTO BOV', 1000, 1000, '01/12/2026')])['conciliacao']['divergencias'], 0)

    def test_saldo_totalmente_reservado_entra_na_conciliacao_sem_receber_baixa(self):
        self.importar([('100 - LAGARTO BOV', 400, 0, '01/12/2026')])
        agregado = self.db.scalar(select(EstoqueAgregado))
        self.assertEqual((agregado.saldo_fisico_kg, agregado.saldo_disponivel_atual_kg), (Decimal('400'), Decimal('0')))
        resultado = self.importar([('100 - LAGARTO BOV', 400, 400, '01/12/2026')])
        self.assertEqual(resultado['conciliacao']['divergencias'], 0)


if __name__ == '__main__':
    unittest.main()
