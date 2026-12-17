# -*- coding: utf-8 -*-
"""
Testes das partes puras do cliente da API do Inter (sem rede).
Rodar:  python test_inter_api.py

Nao faz nenhuma chamada de rede. Para testar o envio de verdade, use
teste_envio_real.py (manual, com confirmacao digitada).
"""

import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import inter_api as I
import validacoes as V

CPF_OK = '52998224725'
CNPJ_OK = '11222333000181'


def _linha(**kw):
    linha = V.linha_vazia()
    linha.update(nome='Fulano de Tal', tipo_chave='email', chave='fulano@ex.com',
                 tipo_doc='CPF', documento=CPF_OK, valor='150,00',
                 data='10/08/2026', seu_numero='REF1')
    linha.update(kw)
    return linha


class TestValorChavePix(unittest.TestCase):

    def test_email(self):
        linha = _linha(tipo_chave='email', chave='fulano@ex.com')
        self.assertEqual(I.valor_chave_pix(linha), 'fulano@ex.com')

    def test_telefone_adiciona_ddi(self):
        linha = _linha(tipo_chave='telefone', chave='(54) 99988-7766')
        self.assertEqual(I.valor_chave_pix(linha), '+5554999887766')

    def test_telefone_ja_com_ddi_nao_duplica(self):
        linha = _linha(tipo_chave='telefone', chave='+55 54 99988-7766')
        self.assertEqual(I.valor_chave_pix(linha), '+5554999887766')

    def test_cpf_cnpj_usa_documento(self):
        linha = _linha(tipo_chave='cpf_cnpj', chave=CNPJ_OK,
                       tipo_doc='CNPJ', documento=CNPJ_OK)
        self.assertEqual(I.valor_chave_pix(linha), CNPJ_OK)

    def test_aleatoria_mantem_como_esta(self):
        uuid = '123e4567-e89b-12d3-a456-426614174000'
        linha = _linha(tipo_chave='aleatoria', chave=uuid)
        self.assertEqual(I.valor_chave_pix(linha), uuid)


class TestMontarPayload(unittest.TestCase):

    def test_estrutura_basica(self):
        linha = _linha(valor='1500,00', data='25/12/2026', seu_numero='NF42')
        payload = I.montar_payload_pix(linha)
        # os campos vao direto na raiz do corpo - sem envelope "chavePix"
        self.assertEqual(payload['valor'], 1500.0)
        self.assertEqual(payload['dataPagamento'], '2026-12-25')
        self.assertEqual(payload['destinatario'], {'tipo': 'CHAVE',
                                                    'chave': 'fulano@ex.com'})
        self.assertEqual(payload['descricao'], 'NF42')

    def test_descricao_cai_para_nome_sem_seu_numero(self):
        linha = _linha(seu_numero='')
        payload = I.montar_payload_pix(linha)
        self.assertEqual(payload['descricao'], 'Fulano de Tal')

    def test_valor_invalido_levanta_erro(self):
        linha = _linha(valor='abc')
        with self.assertRaises(I.ErroInterAPI):
            I.montar_payload_pix(linha)

    def test_descricao_truncada_em_140(self):
        linha = _linha(seu_numero='X' * 200)
        payload = I.montar_payload_pix(linha)
        self.assertEqual(len(payload['descricao']), 140)


class TestClassificarErro(unittest.TestCase):

    def test_chave_nao_cadastrada(self):
        casos = [
            '422 Unprocessable Entity: Chave não cadastrada no DICT',
            'A chave informada não foi encontrada',
            'Chave pix nao localizada para o destinatario',
        ]
        for msg in casos:
            self.assertEqual(I.classificar_erro(msg), 'CHAVE_NAO_CADASTRADA',
                             'mensagem={!r}'.format(msg))

    def test_erro_generico(self):
        casos = [
            '400 Bad Request: O valor não pode ser nulo',
            'Saldo insuficiente para realizar a operacao',
        ]
        for msg in casos:
            self.assertEqual(I.classificar_erro(msg), 'ERRO_GENERICO',
                             'mensagem={!r}'.format(msg))


class TestLogEnvios(unittest.TestCase):

    def setUp(self):
        import tempfile
        self._pasta_tmp = tempfile.mkdtemp()
        self._caminho_original = I.caminho_log
        caminho = os.path.join(self._pasta_tmp, 'log_teste.jsonl')
        I.caminho_log = lambda: caminho
        self._caminho = caminho

    def tearDown(self):
        I.caminho_log = self._caminho_original

    def test_registrar_e_ler_sucesso(self):
        linha = _linha(nome='Fulano', tipo_chave='email', chave='fulano@ex.com')
        resultado = {'numero': 1, 'linha': linha, 'ok': True,
                    'resposta': {'tipoRetorno': 'EFETIVADO',
                                'codigoSolicitacao': 'abc-123'}}
        I.registrar_log(resultado)
        registros = I.ler_log()
        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]['categoria'], 'OK')
        self.assertEqual(registros[0]['chave'], 'fulano@ex.com')
        self.assertEqual(registros[0]['detalhe'], 'abc-123')

    def test_registrar_chave_nao_cadastrada(self):
        linha = _linha(nome='Ciclano', tipo_chave='telefone', chave='54999887766')
        resultado = {'numero': 2, 'linha': linha, 'ok': False,
                    'erro': '422: Chave não cadastrada no DICT'}
        I.registrar_log(resultado)
        registros = I.ler_log()
        self.assertEqual(registros[0]['categoria'], 'CHAVE_NAO_CADASTRADA')
        self.assertEqual(registros[0]['status'], 'ERRO')

    def test_ler_log_sem_arquivo_devolve_vazio(self):
        self.assertEqual(I.ler_log(), [])


class TestCredenciais(unittest.TestCase):

    def test_pasta_fora_do_projeto(self):
        pasta = I.pasta_credenciais()
        projeto = os.path.dirname(os.path.abspath(__file__))
        self.assertNotEqual(os.path.normcase(pasta), os.path.normcase(projeto))
        self.assertIn('GeradorPixInter', pasta)

    def test_ambiente_invalido_levanta_erro(self):
        import tempfile
        import json as _json
        pasta = tempfile.mkdtemp()
        caminho = os.path.join(pasta, 'credenciais.json')
        with open(caminho, 'w', encoding='utf-8') as f:
            _json.dump({'client_id': 'x', 'client_secret': 'y',
                       'ambiente': 'producaoo'}, f)
        certp = os.path.join(pasta, 'certificado.crt')
        keyp = os.path.join(pasta, 'chave.key')
        open(certp, 'w').close()
        open(keyp, 'w').close()
        antigo = I.pasta_credenciais
        I.pasta_credenciais = lambda: pasta
        try:
            with self.assertRaises(I.ErroInterAPI):
                I.carregar_credenciais()
        finally:
            I.pasta_credenciais = antigo


if __name__ == '__main__':
    unittest.main(verbosity=2)
