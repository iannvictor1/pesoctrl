import os
import tempfile
import unittest
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from sqlalchemy import create_engine
from sqlalchemy.orm import Session

from backend import catalogo_produtos as catalogo
from backend.coletor_service import _baixar_por_regra
from backend.database import Base
from backend.models import Caixa, EstoqueAgregado, Pesagem


class CatalogoProdutosTest(unittest.TestCase):
    def setUp(self):
        pasta = tempfile.TemporaryDirectory()
        self.addCleanup(pasta.cleanup)
        self.arquivo = Path(pasta.name) / 'produtos.xlsx'
        self.versao = 0
        for nome, valor in [('ARQUIVO_PRODUTOS', self.arquivo), ('_catalogo', None), ('_assinatura', None), ('_ultimo_erro', None)]:
            mock = patch.object(catalogo, nome, valor)
            mock.start()
            self.addCleanup(mock.stop)
        log = patch.object(catalogo, 'logger')
        self.logger = log.start()
        self.addCleanup(log.stop)

    def marcar_alteracao(self):
        self.versao += 1
        os.utime(self.arquivo, (1_700_000_000 + self.versao,) * 2)

    def salvar(self, linhas, cabecalho=('CODPROD', 'DESCRICAO')):
        wb = Workbook()
        wb.active.append(cabecalho)
        for linha in linhas:
            wb.active.append(linha)
        wb.save(self.arquivo)
        self.marcar_alteracao()

    def test_le_colunas_pelo_nome_e_normaliza_codigos(self):
        self.salvar([(1, ' COSTELA ', 3600), (2, 'BACON', '02723'), (3, 'ACEM', 3096.0), (4, None, 5), (5, 'SEM CODIGO', None), (None, None, None)],
                    ('CUSTO', 'descricao', 'CodProd'))
        self.assertEqual(catalogo.carregar_catalogo(), {'3600': 'COSTELA', '2723': 'BACON', '3096': 'ACEM'})

    def test_atualiza_sem_reiniciar_e_le_so_quando_muda(self):
        self.salvar([(1, 'ANTIGO')])
        self.assertEqual(catalogo.descricao_produto('1'), 'ANTIGO')
        with patch.object(catalogo, 'ler_planilha_produtos') as leitura:
            catalogo.descricao_produto('1')
            leitura.assert_not_called()
        self.salvar([(1, 'NOVO'), (3600, 'COSTELA')])
        self.assertEqual((catalogo.descricao_produto('1'), catalogo.descricao_produto('3600')), ('NOVO', 'COSTELA'))

    def test_falha_mantem_ultima_versao_valida(self):
        self.salvar([(3600, 'COSTELA')])
        catalogo.carregar_catalogo()
        self.arquivo.write_bytes(b'arquivo incompleto')
        self.marcar_alteracao()
        for _ in range(3):
            self.assertEqual(catalogo.descricao_produto('3600'), 'COSTELA')
        self.assertEqual(self.logger.error.call_count, 1)
        self.salvar([('x', 'y')], ('A', 'B'))
        self.assertEqual(catalogo.descricao_produto('3600'), 'COSTELA')
        self.arquivo.unlink()
        self.assertEqual(catalogo.descricao_produto('3600'), 'COSTELA')
        self.salvar([(3600, 'COSTELA NOVA')])
        self.assertEqual(catalogo.descricao_produto('3600'), 'COSTELA NOVA')

    def test_sem_planilha_desde_o_inicio(self):
        with self.assertRaises(catalogo.CatalogoIndisponivel):
            catalogo.carregar_catalogo()

    def test_baixa_usa_codigo_completo_e_nome_da_planilha(self):
        self.salvar([(607, 'PRODUTO 607'), (3600, 'COSTELA PLANILHA')])
        engine = create_engine('sqlite://')
        self.addCleanup(engine.dispose)
        Base.metadata.create_all(engine)
        with Session(engine) as db:
            for codigo, descricao in [('607', 'PRODUTO 607'), ('3600', 'COSTELA ESTOQUE')]:
                db.add(EstoqueAgregado(importacao_id='t', importado_em=datetime.now(), produto_codigo=codigo, produto_descricao=descricao,
                                       saldo_disponivel_atual_kg=Decimal('100'), status='ativo'))
            pesagem = Pesagem(impressora_id='impressora_1', impressora_nome='Impressora 1', descricao='COSTELA ESTOQUE')
            db.add(pesagem)
            db.flush()
            db.add(Caixa(codigo_caixa='CX-1', pesagem_id=pesagem.id, sequencia=1, data_hora=datetime.now(), impressora_id='impressora_1',
                         impressora_nome='Impressora 1', descricao='COSTELA ESTOQUE', peso_kg=Decimal('15.000'), validade='09/01/2027', status='em_estoque'))
            db.flush()

            def baixar(codigo):
                return _baixar_por_regra(db, codigo, codigo)

            # 3607 não tem estoque: não pode baixar o saldo do 607.
            _, agregado, status, _, dados = baixar('02000000000036073715.0015270109')
            self.assertEqual((agregado, status, dados['produto_codigo']), (None, 'nao_encontrada', '3607'))
            # Caixa impressa com o nome do estoque continua localizada.
            caixa, _, status, _, dados = baixar('02000000000036003715.0015270109')
            self.assertEqual((caixa.codigo_caixa, status, dados['produto_descricao']), ('CX-1', 'baixada_caixa_exata', 'COSTELA PLANILHA'))
            _, agregado, status, _, dados = baixar('02000000000036003716.0015270109')
            self.assertEqual((agregado.produto_codigo, status, dados['produto_descricao']), ('3600', 'baixada_agregado_produto', 'COSTELA PLANILHA'))
            # Sem a planilha, a baixa continua e usa o nome do estoque.
            with patch.object(catalogo, 'carregar_catalogo', side_effect=catalogo.CatalogoIndisponivel):
                _, agregado, status, _, dados = baixar('02000000000036003717.0015270109')
            self.assertEqual((status, dados['produto_descricao']), ('baixada_agregado_produto', 'COSTELA ESTOQUE'))


if __name__ == '__main__':
    unittest.main()
