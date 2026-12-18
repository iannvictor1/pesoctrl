import unittest
import os
import uuid
from io import BytesIO
from urllib.parse import unquote
from openpyxl import load_workbook
from concurrent.futures import ThreadPoolExecutor
from unittest.mock import patch

from fastapi import FastAPI
from fastapi.testclient import TestClient
from sqlalchemy import create_engine, select
from sqlalchemy.orm import Session
from sqlalchemy.pool import StaticPool
from sqlalchemy.schema import CreateSchema, DropSchema

from backend.database import Base, get_db
from backend.inventario import router
from backend.models import InventarioCaixa, EstoqueAgregado


class InventarioTest(unittest.TestCase):
    def setUp(self):
        # Os testes não dependem do produtos.xlsx real.
        self.produtos = {'123': 'Carne teste', '607': 'Produto 607', '3506': 'Sobrepaleta', '3600': 'Costela cordeiro'}
        catalogo = patch('backend.catalogo_produtos.carregar_catalogo', side_effect=lambda: self.produtos)
        self.catalogo = catalogo.start()
        self.addCleanup(catalogo.stop)
        self.schema = None
        if os.environ.get('INVENTARIO_TEST_POSTGRES') == '1':
            from backend.database import engine
            self.schema = 'teste_inventario_' + uuid.uuid4().hex
            self.base_engine = engine
            with engine.begin() as conn:
                conn.execute(CreateSchema(self.schema))
            self.engine = engine.execution_options(schema_translate_map={None: self.schema})
        else:
            self.engine = create_engine('sqlite://', connect_args={'check_same_thread': False}, poolclass=StaticPool)
        Base.metadata.create_all(self.engine)
        app = FastAPI()
        app.include_router(router)

        def session():
            with Session(self.engine, expire_on_commit=False) as db:
                yield db
        app.dependency_overrides[get_db] = session
        self.client = TestClient(app)

    def tearDown(self):
        self.client.close()
        if self.schema:
            with self.base_engine.begin() as conn:
                conn.execute(DropSchema(self.schema, cascade=True))
        self.engine.dispose()

    def test_operador_obrigatorio_e_persistido(self):
        self.assertEqual(self.client.post('/api/inventarios').status_code, 422)
        for payload in [{}, {'operador_nome': None}, {'operador_nome': ''},
                        {'operador_nome': '   '}, {'operador_nome': 'a' * 121}]:
            self.assertEqual(self.client.post('/api/inventarios', json=payload).status_code, 422)
        self.assertEqual(self.client.get('/api/inventarios').json(), [])
        response = self.client.post('/api/inventarios', json={'operador_nome': '  João Silva  '})
        self.assertEqual(response.status_code, 200)
        inv = response.json()['id']
        for dados in [response.json(), self.client.get(f'/api/inventarios/{inv}').json(),
                      self.client.get('/api/inventarios').json()[0],
                      self.client.get('/api/inventarios/resumos').json()[0],
                      self.client.post(f'/api/inventarios/{inv}/encerrar').json()]:
            self.assertEqual(dados['operador_nome'], 'João Silva')
        wb = load_workbook(BytesIO(self.client.get(f'/api/inventarios/{inv}/exportar').content))
        self.assertEqual(wb['Resumo']['B10'].value, 'João Silva')

    def test_migracao_preserva_inventario_antigo(self):
        from unittest.mock import patch
        from sqlalchemy import text
        from backend.database import ensure_runtime_schema

        engine = create_engine('sqlite://')
        try:
            with engine.begin() as conn:
                conn.execute(text('CREATE TABLE caixas (id INTEGER, codigo_barras_original TEXT)'))
                conn.execute(text('CREATE TABLE inventarios (id INTEGER PRIMARY KEY, status VARCHAR(20))'))
                conn.execute(text("INSERT INTO inventarios (id, status) VALUES (1, 'encerrado')"))
            with patch('backend.database.engine', engine):
                ensure_runtime_schema()
                ensure_runtime_schema()
            with engine.connect() as conn:
                self.assertEqual(tuple(conn.execute(text('SELECT id, status, operador_nome, peso_padrao FROM inventarios')).one()), (1, 'encerrado', None, 0))
        finally:
            engine.dispose()

    @unittest.skipUnless(os.environ.get('INVENTARIO_TEST_POSTGRES') == '1', 'Concorrência requer PostgreSQL')
    def test_coletores_simultaneos(self):
        inv, pallet, path = self.criar()
        outro = self.novo_pallet(inv)
        inv2, pallet2, path2 = self.criar()
        destinos = [path, f'/api/inventarios/{inv}/pallets/{outro}', path2]

        def bipar(n):
            return self.client.post(destinos[n % 3] + '/caixas', json=dict(
                codigo='ETIQUETA-REPETIDA', descricao='Produto concorrente',
                validade='2027-01-31', peso_kg='10.125', leitura_id=f'simultanea-{n}',
                coletor_nome=f'Coletor {n % 3 + 1}', confirmar_repetida=True,
            ))

        with ThreadPoolExecutor(max_workers=6) as pool:
            respostas = list(pool.map(bipar, range(30)))
        self.assertTrue(all(r.status_code == 200 for r in respostas), [r.text for r in respostas if r.status_code != 200])
        with ThreadPoolExecutor(max_workers=3) as pool:
            repetidas = list(pool.map(bipar, [0, 0, 0]))
        self.assertEqual(len({r.json()['id'] for r in repetidas}), 1)
        dados = self.client.get(f'/api/inventarios/{inv}').json()
        dados2 = self.client.get(f'/api/inventarios/{inv2}').json()
        for p in dados['pallets'] + dados2['pallets']:
            self.assertEqual(len(p['caixas']), 10)
            self.assertEqual(len({c['coletor_nome'] for c in p['caixas']}), 1)
            self.assertEqual(sum(float(c['peso_kg']) for c in p['caixas']), 101.25)

    def novo_pallet(self, inv):
        resposta = self.client.post(f'/api/inventarios/{inv}/pallets', json={'unitizador': '000123'})
        self.assertEqual(resposta.status_code, 200, resposta.text)
        pallet = resposta.json()['id']
        resposta = self.client.post(f'/api/inventarios/{inv}/pallets/{pallet}/endereco', json={'codigo': '1959947609'})
        self.assertEqual(resposta.status_code, 200, resposta.text)
        return pallet

    def test_fluxo_unitizador_endereco_e_caixas(self):
        inv = self.client.post('/api/inventarios', json={'operador_nome': 'Maria Silva'}).json()['id']
        base = f'/api/inventarios/{inv}/pallets'
        self.assertEqual(self.client.post(base).status_code, 422)
        self.assertEqual(self.client.post(base, json={'unitizador': '   '}).status_code, 422)
        primeiro = self.client.post(base, json={'unitizador': '0000123'}).json()
        segundo = self.client.post(base, json={'unitizador': '0000123'}).json()
        self.assertNotEqual(primeiro['id'], segundo['id'])
        self.assertEqual(primeiro['unitizador'], '0000123')
        path = f"{base}/{primeiro['id']}"
        caixa = dict(codigo='CX', descricao='Produto', validade='2027-01-31', peso_kg='1.250')
        self.assertEqual(self.client.post(path + '/caixas', json=caixa).status_code, 409)
        self.assertEqual(self.client.post(path + '/endereco', json={'codigo': 'inexistente'}).status_code, 422)
        self.assertEqual(self.client.post(path + '/caixas', json=caixa).status_code, 409)
        endereco = self.client.post(path + '/endereco', json={'codigo': ' 2015154011\r\n'}).json()
        self.assertEqual(endereco['endereco'], 'R 1 ; C 1 ; A 3 ; AP 2')
        self.assertEqual(endereco['endereco_codigo'], '2015154011')
        self.assertEqual(self.client.post(path + '/caixas', json=caixa).status_code, 200)
        self.assertEqual(self.client.post(path + '/endereco', json={'codigo': '2015154011'}).status_code, 200)
        self.assertEqual(self.client.post(path + '/endereco', json={'codigo': '1959947609'}).status_code, 409)
        dados = self.client.get(f'/api/inventarios/{inv}').json()['pallets']
        self.assertEqual(dados[0]['unitizador'], '0000123')
        self.assertEqual(dados[0]['endereco'], endereco['endereco'])
        self.assertIsNone(dados[1]['endereco'])
        self.assertEqual(dados[1]['caixas'], [])
        self.client.post(path + '/encerrar')
        self.assertEqual(self.client.post(path + '/endereco', json={'codigo': '2015154011'}).status_code, 409)

    def test_migracao_preserva_pallet_antigo(self):
        from unittest.mock import patch
        from sqlalchemy import text, inspect
        from backend.database import ensure_runtime_schema
        engine = create_engine('sqlite://')
        try:
            with engine.begin() as conn:
                conn.execute(text('CREATE TABLE caixas (id INTEGER PRIMARY KEY)'))
                conn.execute(text('CREATE TABLE inventario_pallets (id INTEGER PRIMARY KEY)'))
                conn.execute(text('INSERT INTO inventario_pallets (id) VALUES (1)'))
            with patch('backend.database.engine', engine):
                ensure_runtime_schema()
                ensure_runtime_schema()
            self.assertTrue({'unitizador', 'endereco_codigo', 'endereco'}.issubset(
                {c['name'] for c in inspect(engine).get_columns('inventario_pallets')}))
            with engine.connect() as conn:
                self.assertEqual(conn.execute(text('SELECT id, unitizador, endereco FROM inventario_pallets')).one(), (1, None, None))
        finally:
            engine.dispose()

    def criar(self):
        inv = self.client.post('/api/inventarios', json={'operador_nome': 'Maria Silva'}).json()['id']
        pallet = self.novo_pallet(inv)
        return inv, pallet, f'/api/inventarios/{inv}/pallets/{pallet}'

    def test_separacao_persistencia_duplicidade_e_encerramento(self):
        inv, pallet, path = self.criar()
        inv2, pallet2, path2 = self.criar()
        payload = dict(codigo='CX-TESTE', descricao='Produto teste', validade='2027-01-31', peso_kg='12.345', leitura_id='leitura-1')
        self.assertEqual(self.client.post(path+'/caixas', json=payload).status_code, 200)
        self.assertEqual(self.client.post(path+'/caixas', json=payload).status_code, 200)
        for n in range(2, 6):
            self.assertEqual(self.client.post(path+'/caixas', json={**payload, 'leitura_id': f'leitura-{n}', 'confirmar_repetida': True}).status_code, 200)
        self.assertEqual(self.client.post(f'/api/inventarios/{inv}/pallets/{pallet2}/caixas', json=payload).status_code, 404)
        self.assertEqual(self.client.post(path2+'/caixas', json=payload).status_code, 200)
        with Session(self.engine) as db:
            caixas = db.scalars(select(InventarioCaixa)).all()
            self.assertEqual(len(caixas), 6)
            self.assertEqual(str(caixas[0].peso_kg), '12.345')
            self.assertEqual(caixas[0].validade, '31/01/2027')
        self.assertEqual(self.client.post(f'/api/inventarios/{inv}/encerrar').status_code, 409)
        self.assertEqual(self.client.post(path+'/encerrar').status_code, 200)
        self.assertEqual(self.client.post(path+'/caixas', json={**payload, 'codigo': 'OUTRO'}).status_code, 409)
        self.assertEqual(self.client.post(f'/api/inventarios/{inv}/encerrar').status_code, 200)
        self.assertEqual(self.client.post(f'/api/inventarios/{inv}/pallets', json={'unitizador': '001'}).status_code, 409)
        self.assertEqual(len(self.client.get(f'/api/inventarios/{inv2}').json()['pallets'][0]['caixas']), 1)

    def test_reabrir_inventario(self):
        inv, pallet, path = self.criar()
        payload = dict(codigo='CX-REABRIR', descricao='Produto', validade='2027-01-31', peso_kg='10.000')
        self.assertEqual(self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'a'}).status_code, 200)
        self.assertEqual(self.client.post(f'/api/inventarios/{inv}/reabrir').status_code, 409)
        self.client.post(path+'/encerrar')
        self.assertEqual(self.client.post(f'/api/inventarios/{inv}/encerrar').status_code, 200)
        self.assertEqual(self.client.post(f'/api/inventarios/{inv}/pallets', json={'unitizador': '001'}).status_code, 409)
        reaberto = self.client.post(f'/api/inventarios/{inv}/reabrir')
        self.assertEqual(reaberto.status_code, 200)
        self.assertEqual((reaberto.json()['status'], reaberto.json()['fim']), ('aberto', None))
        self.assertEqual(self.client.post(f'/api/inventarios/{inv+999}/reabrir').status_code, 404)
        # O pallet antigo segue encerrado; as novas caixas vão para um novo pallet.
        self.assertEqual(self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'b'}).status_code, 409)
        novo = f'/api/inventarios/{inv}/pallets/{self.novo_pallet(inv)}'
        # A caixa de antes do encerramento continua valendo para a etiqueta repetida.
        self.assertEqual(self.client.post(novo+'/caixas', json={**payload, 'leitura_id': 'c'}).json()['detail']['tipo'], 'codigo_repetido')
        self.assertEqual(self.client.post(novo+'/caixas', json={**payload, 'leitura_id': 'c', 'confirmar_repetida': True}).status_code, 200)
        detalhe = self.client.get(f'/api/inventarios/{inv}').json()
        self.assertEqual([len(p['caixas']) for p in detalhe['pallets']], [1, 1])

    def test_etiqueta_automatica_e_dados_invalidos(self):
        inv, pallet, path = self.criar()
        with Session(self.engine) as db:
            db.add(EstoqueAgregado(importacao_id='teste', produto_codigo='123', produto_descricao='Nome antigo do estoque', saldo_disponivel_atual_kg=100))
            db.commit()
        resposta = self.client.post(path+'/caixas', json={'codigo': 'LA,001233712.34515270131'})
        self.assertEqual(resposta.status_code, 200, resposta.text)
        self.assertEqual(resposta.json()['descricao'], 'Carne teste')
        self.assertEqual(resposta.json()['validade'], '31/01/2027')
        self.assertEqual(self.client.post(path+'/caixas', json={'codigo': 'DESCONHECIDO'}).status_code, 422)
        payload = dict(codigo='OUTRO', descricao='Produto', validade='31/02/2027', peso_kg='10')
        self.assertEqual(self.client.post(path+'/caixas', json=payload).status_code, 422)
        self.assertEqual(self.client.post(path+'/caixas', json={**payload, 'peso_kg': '-1'}).status_code, 422)
        with Session(self.engine) as db:
            self.assertEqual(db.scalar(select(EstoqueAgregado.saldo_disponivel_atual_kg)), 100)

    def test_etiqueta_com_15_e_37_no_peso(self):
        from decimal import Decimal
        from backend.coletor_service import interpretar_etiqueta
        for centavos in range(100, 10000):
            peso = Decimal(centavos) / 100
            texto = format(peso.normalize(), 'f')
            for gtin in ('00000000003506', '00000000003706', '00000000001537'):
                dados = interpretar_etiqueta(f'LA,02{gtin}37{texto}15271105')
                self.assertEqual(dados['peso_lido_kg'], peso, texto)
                self.assertEqual(dados['validade_lida'], '05/11/2027', texto)
                self.assertEqual(dados['produto_codigo'], gtin.lstrip('0'), texto)
        # Formatos fora do padrão continuam com a interpretação anterior.
        self.assertEqual(interpretar_etiqueta('001233712.34515270131')['peso_lido_kg'], Decimal('12.345'))
        concatenada = interpretar_etiqueta('020200000000002723378.815261105372515271107')
        self.assertEqual((concatenada['peso_lido_kg'], concatenada['validade_lida']), (Decimal('25.000'), '07/11/2027'))

    def test_caixa_com_peso_terminado_em_15_e_37(self):
        inv, pallet, path = self.criar()
        for codigo, peso in [('02000000000035063722.1515271105', '22.150'), ('02000000000035063721.3715271105', '21.370')]:
            resposta = self.client.post(path+'/caixas', json={'codigo': codigo})
            self.assertEqual(resposta.status_code, 200, resposta.text)
            self.assertEqual((float(resposta.json()['peso_kg']), resposta.json()['validade']), (float(peso), '05/11/2027'))

    def test_produto_vem_da_planilha_com_codigo_completo(self):
        inv, pallet, path = self.criar()
        resposta = self.client.post(path+'/caixas', json={'codigo': '02000000000036003715.0015270109'})
        self.assertEqual(resposta.status_code, 200, resposta.text)
        self.assertEqual(resposta.json()['descricao'], 'Costela cordeiro')
        # 3607 não está na planilha: não pode virar o produto 607, nem usar o nome do estoque.
        with Session(self.engine) as db:
            db.add(EstoqueAgregado(importacao_id='teste', produto_codigo='3607', produto_descricao='Nome do estoque', saldo_disponivel_atual_kg=100))
            db.commit()
        for codigo in ['02000000000036073715.0015270109', '0036073715.0015270109']:
            resposta = self.client.post(path+'/caixas', json={'codigo': codigo})
            self.assertEqual(resposta.status_code, 422)
            self.assertIn('nome (produto 3607 não está na planilha de produtos)', resposta.json()['detail'])
            self.assertNotIn('peso', resposta.json()['detail'])
        # O nome informado manualmente continua aceito.
        resposta = self.client.post(path+'/caixas', json={'codigo': '02000000000036073715.0015270109', 'descricao': 'Manual'})
        self.assertEqual((resposta.status_code, resposta.json()['descricao']), (200, 'Manual'))

    def test_planilha_indisponivel(self):
        from backend.catalogo_produtos import CatalogoIndisponivel
        inv, pallet, path = self.criar()
        self.catalogo.side_effect = CatalogoIndisponivel('arquivo ausente')
        etiqueta = {'codigo': '02000000000036003715.0015270109'}
        resposta = self.client.post(path+'/caixas', json=etiqueta)
        self.assertEqual(resposta.status_code, 503)
        self.assertIn('produtos.xlsx', resposta.json()['detail'])
        self.assertEqual(self.client.post(path+'/caixas', json={**etiqueta, 'descricao': 'Manual'}).status_code, 200)

    def test_etiqueta_repetida_exige_confirmacao(self):
        inv, pallet, path = self.criar()
        outro = f'/api/inventarios/{inv}/pallets/{self.novo_pallet(inv)}'
        inv2, pallet2, path2 = self.criar()
        payload = dict(codigo='CX-IGUAL', descricao='Produto', validade='2027-01-31', peso_kg='22.680')
        primeira = self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'a'})
        self.assertEqual(primeira.status_code, 200)
        for destino, leitura in [(path, 'b'), (outro, 'c')]:
            resposta = self.client.post(destino+'/caixas', json={**payload, 'leitura_id': leitura})
            self.assertEqual(resposta.status_code, 409)
            detalhe = resposta.json()['detail']
            self.assertEqual(detalhe['tipo'], 'codigo_repetido')
            self.assertEqual(detalhe['caixas'][0]['id'], primeira.json()['id'])
            self.assertIn(f"caixa #{primeira.json()['id']}", detalhe['mensagem'])
        # Reenvio da mesma leitura já gravada continua idempotente.
        self.assertEqual(self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'a'}).json()['id'], primeira.json()['id'])
        confirmada = self.client.post(outro+'/caixas', json={**payload, 'leitura_id': 'c', 'confirmar_repetida': True})
        self.assertEqual(confirmada.status_code, 200)
        self.assertIn('2 vezes', self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'd'}).json()['detail']['mensagem'])
        # Em outro inventário o mesmo código é livre.
        self.assertEqual(self.client.post(path2+'/caixas', json={**payload, 'leitura_id': 'e'}).status_code, 200)
        with Session(self.engine) as db:
            self.assertEqual(len(db.scalars(select(InventarioCaixa).where(InventarioCaixa.inventario_id == inv)).all()), 2)

    def test_peso_padrao_nao_pergunta_repetida(self):
        inv = self.client.post('/api/inventarios', json={'operador_nome': 'Maria Silva', 'peso_padrao': True}).json()
        self.assertTrue(inv['peso_padrao'])
        self.assertFalse(self.client.post('/api/inventarios', json={'operador_nome': 'Maria Silva'}).json()['peso_padrao'])
        path = f"/api/inventarios/{inv['id']}/pallets/{self.novo_pallet(inv['id'])}"
        payload = dict(codigo='CX-PADRAO', descricao='Produto', validade='2027-01-31', peso_kg='20.000')
        for leitura in 'abc':
            resposta = self.client.post(path+'/caixas', json={**payload, 'leitura_id': leitura})
            self.assertEqual(resposta.status_code, 200, resposta.text)
        # Reenvio da mesma leitura continua sem duplicar.
        self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'a'})
        detalhe = self.client.get(f"/api/inventarios/{inv['id']}").json()
        self.assertTrue(detalhe['peso_padrao'])
        self.assertEqual(len(detalhe['pallets'][0]['caixas']), 3)
        self.assertTrue(self.client.get('/api/inventarios/resumos').json()[1]['peso_padrao'])
        wb = load_workbook(BytesIO(self.client.get(f"/api/inventarios/{inv['id']}/exportar").content))
        self.assertEqual((wb['Resumo']['A11'].value, wb['Resumo']['B11'].value), ('Tipo', 'Peso padrão'))

    def test_apagar_inventario(self):
        inv, pallet, path = self.criar()
        inv2, pallet2, path2 = self.criar()
        payload = dict(codigo='CX-APAGAR', descricao='Produto', validade='2027-01-31', peso_kg='10.000')
        self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'a'})
        self.client.post(path2+'/caixas', json={**payload, 'leitura_id': 'b'})
        resposta = self.client.delete(f'/api/inventarios/{inv}')
        self.assertEqual(resposta.status_code, 200)
        self.assertEqual((resposta.json()['pallets_apagados'], resposta.json()['caixas_apagadas']), (1, 1))
        self.assertEqual(self.client.get(f'/api/inventarios/{inv}').status_code, 404)
        self.assertEqual(self.client.delete(f'/api/inventarios/{inv}').status_code, 404)
        self.assertEqual(self.client.post(path+'/caixas', json={**payload, 'leitura_id': 'c'}).status_code, 404)
        # Os outros inventários ficam intactos.
        self.assertEqual([i['id'] for i in self.client.get('/api/inventarios').json()], [inv2])
        with Session(self.engine) as db:
            self.assertEqual([c.inventario_id for c in db.scalars(select(InventarioCaixa))], [inv2])

    def test_resumos_pallets_sem_multiplicar_caixas(self):
        inv, pallet, path = self.criar()
        vazio = self.client.post('/api/inventarios', json={'operador_nome': 'Maria Silva'}).json()['id']
        outro = self.novo_pallet(inv)
        for numero, destino in enumerate([path, path, f'/api/inventarios/{inv}/pallets/{outro}']):
            response = self.client.post(destino + '/caixas', json=dict(
                codigo='REPETIDO', descricao='Produto', validade='2027-01-31',
                peso_kg='12.345', leitura_id=f'resumo-{numero}', confirmar_repetida=True,
            ))
            self.assertEqual(response.status_code, 200)
        response = self.client.get('/api/inventarios/resumos')
        self.assertEqual(response.status_code, 200)
        resumos = {r['id']: r for r in response.json()}
        self.assertEqual(resumos[inv]['total_pallets'], 2)
        self.assertEqual(resumos[inv]['total_caixas'], 3)
        self.assertEqual(float(resumos[inv]['peso_total_kg']), 37.035)
        self.assertEqual(resumos[vazio]['total_pallets'], 0)
        self.assertEqual(resumos[vazio]['total_caixas'], 0)
        self.assertEqual(float(resumos[vazio]['peso_total_kg']), 0)

    def test_exportacao_excel(self):
        inv, pallet, path = self.criar()
        self.criar()  # Outro inventário não deve aparecer na exportação.
        for n in range(2):
            self.client.post(path + '/caixas', json=dict(
                codigo='00012345678901234567890', descricao='=PRODUTO',
                validade='2027-01-31', peso_kg='12.345', coletor_nome='=COLETOR', leitura_id=f'excel-{n}', confirmar_repetida=True,
            ))
        self.assertEqual(self.client.post(path + '/caixas', json={'codigo': '02000000000036003715.0015270109'}).status_code, 200)
        self.client.post(path + '/encerrar')
        self.client.post(f'/api/inventarios/{inv}/encerrar')
        response = self.client.get(f'/api/inventarios/{inv}/exportar')
        self.assertEqual(response.status_code, 200)
        nome = unquote(response.headers['content-disposition'].split("filename*=UTF-8''")[1])
        self.assertEqual(nome, f'inventario_{inv} - =PRODUTO - 3600 - Costela cordeiro.xlsx')
        wb = load_workbook(BytesIO(response.content))
        self.assertEqual(wb.sheetnames, ['Resumo', 'Pallets', 'Caixas'])
        self.assertEqual(wb['Resumo']['B2'].value, 'encerrado')
        self.assertEqual(wb['Resumo']['B7'].value, 3)
        self.assertEqual(wb['Resumo']['B8'].value, 39.69)
        self.assertEqual(wb['Pallets']['G2'].value, 39.69)
        self.assertEqual(wb['Caixas'].max_row, 4)
        self.assertEqual(wb['Caixas']['A2'].value, inv)
        self.assertEqual(wb['Caixas']['B2'].value, pallet)
        self.assertEqual([c.value for c in wb['Caixas'][1]][3:5], ['Código do produto', 'Produto'])
        # Etiqueta sem código de produto fica em branco; a padrão traz o código como número.
        self.assertIsNone(wb['Caixas']['D2'].value)
        self.assertEqual((wb['Caixas']['D4'].value, wb['Caixas']['D4'].data_type), (3600, 'n'))
        self.assertEqual((wb['Caixas']['E4'].value, wb['Caixas']['G4'].value), ('Costela cordeiro', 15))
        self.assertEqual(wb['Caixas']['G4'].number_format, '#,##0.000')
        self.assertEqual(wb['Caixas']['E2'].value, '=PRODUTO')
        self.assertEqual(wb['Caixas']['E2'].data_type, 's')
        self.assertEqual(wb['Caixas']['H2'].data_type, 's')
        self.assertEqual(wb['Caixas']['G2'].value, 12.345)
        self.assertEqual(wb['Pallets']['I2'].value, '000123')
        self.assertEqual(wb['Caixas']['J2'].value, '000123')
        self.assertEqual(wb['Caixas']['K2'].value, 'R 1 ; C 1 ; A 1 ; AP 1')
        self.assertEqual(wb['Caixas']['L2'].value, '1959947609')
        vazio = self.client.post('/api/inventarios', json={'operador_nome': 'Maria Silva'}).json()['id']
        response = self.client.get(f'/api/inventarios/{vazio}/exportar')
        wb = load_workbook(BytesIO(response.content))
        self.assertEqual(wb['Resumo']['B8'].value, 0)
        self.assertEqual(wb['Caixas'].max_row, 1)
        self.assertEqual(self.client.get('/api/inventarios/999999/exportar').status_code, 404)

    def test_descricao_e_nome_do_inventario(self):
        inv, pallet, path = self.criar()
        vazio = self.client.post('/api/inventarios', json={'operador_nome': 'Maria Silva'}).json()['id']
        for codigo in ['02000000000036003715.0015270109', '02000000000036003716.0015270109']:
            self.assertEqual(self.client.post(path + '/caixas', json={'codigo': codigo}).status_code, 200)
        esperado = [{'codigo': '3600', 'descricao': 'Costela cordeiro'}]
        for rota in ['/api/inventarios', '/api/inventarios/resumos']:
            inventarios = {i['id']: i for i in self.client.get(rota).json()}
            self.assertEqual(inventarios[inv]['produtos'], esperado)
            self.assertEqual(inventarios[vazio]['produtos'], [])
        self.assertEqual(self.client.get(f'/api/inventarios/{inv}').json()['produtos'], esperado)
        response = self.client.get(f'/api/inventarios/{inv}/exportar')
        nome = unquote(response.headers['content-disposition'].split("filename*=UTF-8''")[1])
        self.assertEqual(nome, f'inventario_{inv} - 3600 - Costela cordeiro.xlsx')


if __name__ == '__main__':
    unittest.main()
