# -*- coding: utf-8 -*-
"""
Testes das funcoes puras de validacao/normalizacao.
Rodar:  python test_validacoes.py     (ou pytest test_validacoes.py)

Nenhum documento real aqui: os CPFs/CNPJs abaixo sao gerados so para bater
o digito verificador.
"""

import os
import sys
import unittest
from datetime import date
from decimal import Decimal

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import validacoes as V


CPF_OK = '52998224725'          # DV valido
CPF_RUIM = '52998224724'
CNPJ_OK = '11222333000181'      # DV valido
CNPJ_RUIM = '11222333000182'
TELEFONE_COMO_CPF = '54999887766'   # 11 digitos, DDD 54, nao fecha como CPF


class TestCPFCNPJ(unittest.TestCase):

    def test_cpf_valido(self):
        self.assertTrue(V.valida_cpf(CPF_OK))
        self.assertTrue(V.valida_cpf('529.982.247-25'))

    def test_cpf_invalido(self):
        self.assertFalse(V.valida_cpf(CPF_RUIM))
        self.assertFalse(V.valida_cpf('11111111111'))
        self.assertFalse(V.valida_cpf('123'))
        self.assertFalse(V.valida_cpf(''))

    def test_cnpj(self):
        self.assertTrue(V.valida_cnpj(CNPJ_OK))
        self.assertTrue(V.valida_cnpj('11.222.333/0001-81'))
        self.assertFalse(V.valida_cnpj(CNPJ_RUIM))
        self.assertFalse(V.valida_cnpj('00000000000000'))

    def test_zero_a_esquerda_preservado(self):
        self.assertEqual(V.so_digitos('000.000.001-91'), '00000000191')


class TestTelefone(unittest.TestCase):

    def test_valido(self):
        self.assertTrue(V.valida_telefone('54999887766'))
        self.assertTrue(V.valida_telefone('(54) 99988-7766'))
        self.assertTrue(V.valida_telefone('+5554999887766'))
        self.assertTrue(V.valida_telefone('5432223344'))

    def test_invalido(self):
        self.assertFalse(V.valida_telefone('999887766'))     # sem DDD
        self.assertFalse(V.valida_telefone('20999887766'))   # DDD inexistente
        self.assertFalse(V.valida_telefone('54899887766'))   # 11 digitos sem 9

    def test_parece_telefone(self):
        self.assertTrue(V.parece_telefone(TELEFONE_COMO_CPF))
        self.assertFalse(V.parece_telefone('00000000191'))   # DDD 00


class TestChave(unittest.TestCase):

    def test_email(self):
        self.assertTrue(V.valida_email('fulano@empresa.com.br'))
        self.assertFalse(V.valida_email('fulano@empresa'))
        self.assertFalse(V.valida_email('fulano.empresa.com'))

    def test_uuid(self):
        self.assertTrue(V.valida_uuid(
            '123e4567-e89b-12d3-a456-426614174000'))
        self.assertFalse(V.valida_uuid('123e4567e89b12d3a456426614174000'))
        self.assertFalse(V.valida_uuid('nao-e-uuid'))

    def test_inferencia(self):
        self.assertEqual(V.infere_tipo_chave('a@b.com'), 'email')
        self.assertEqual(
            V.infere_tipo_chave('123e4567-e89b-12d3-a456-426614174000'),
            'aleatoria')
        self.assertEqual(V.infere_tipo_chave('(54) 99988-7766'), 'telefone')
        self.assertEqual(V.infere_tipo_chave(CPF_OK, CPF_OK), 'cpf_cnpj')
        self.assertEqual(V.infere_tipo_doc(CNPJ_OK), 'CNPJ')
        self.assertEqual(V.infere_tipo_doc(CPF_OK), 'CPF')


class TestValor(unittest.TestCase):

    def test_formatos(self):
        casos = [('150', Decimal('150')),
                 ('150,00', Decimal('150.00')),
                 ('1.500,00', Decimal('1500.00')),
                 ('1,500.00', Decimal('1500.00')),
                 ('R$ 150,00', Decimal('150.00')),
                 (1500.5, Decimal('1500.5')),
                 ('1.500', Decimal('1500'))]
        for entrada, esperado in casos:
            dec, _, _ = V.parse_valor(entrada)
            self.assertEqual(dec, esperado, 'entrada={!r}'.format(entrada))

    def test_casas_decimais(self):
        _, casas, _ = V.parse_valor('10,555')
        self.assertEqual(casas, 3)
        _, casas, _ = V.parse_valor('10,55')
        self.assertEqual(casas, 2)

    def test_invalido(self):
        dec, _, _ = V.parse_valor('abc')
        self.assertIsNone(dec)
        dec, _, _ = V.parse_valor('')
        self.assertIsNone(dec)

    def test_formata_texto(self):
        self.assertEqual(V.formata_valor_texto(Decimal('150')), '150,00')
        self.assertEqual(V.formata_valor_texto(Decimal('1500.5')), '1500,50')


class TestData(unittest.TestCase):

    def test_formatos(self):
        for entrada in ('10/08/2026', '10-08-2026', '2026-08-10',
                        '2026-08-10 00:00:00'):
            self.assertEqual(V.parse_data(entrada), date(2026, 8, 10),
                             'entrada={}'.format(entrada))

    def test_serial_excel(self):
        self.assertEqual(V.parse_data('45879'), date(2025, 8, 10))

    def test_invalido(self):
        self.assertIsNone(V.parse_data('32/13/2026'))
        self.assertIsNone(V.parse_data('sem data'))


class TestNormalizacao(unittest.TestCase):

    def test_nome_e_seu_numero(self):
        linha = V.linha_vazia()
        linha['nome'] = '  Joao   da   Silva  '
        linha['seu_numero'] = 'REF; 001 '
        nova, correcoes = V.normalizar_linha(linha, 1)
        self.assertEqual(nova['nome'], 'Joao da Silva')
        self.assertEqual(nova['seu_numero'], 'REF001')
        self.assertTrue(len(correcoes) >= 2)

    def test_tipos_padronizados(self):
        linha = V.linha_vazia()
        linha['tipo_chave'] = 'E-Mail'
        linha['tipo_doc'] = 'fisica'
        nova, _ = V.normalizar_linha(linha, 1)
        self.assertEqual(nova['tipo_chave'], 'email')
        self.assertEqual(nova['tipo_doc'], 'CPF')

    def test_documento_so_digitos(self):
        linha = V.linha_vazia()
        linha['documento'] = '000.000.001-91'
        nova, _ = V.normalizar_linha(linha, 1)
        self.assertEqual(nova['documento'], '00000000191')


def _linha(**kw):
    linha = V.linha_vazia()
    linha.update(kw)
    return linha


def _campos_com(alertas, nivel):
    return {a.campo for a in alertas if a.nivel == nivel}


class TestValidarLinha(unittest.TestCase):

    hoje = date(2026, 8, 10)

    def test_linha_perfeita(self):
        linha = _linha(nome='Empresa Exemplo LTDA', tipo_chave='cpf_cnpj',
                       chave=CNPJ_OK, tipo_doc='CNPJ', documento=CNPJ_OK,
                       valor='1500,00', data='11/08/2026')
        self.assertEqual(V.validar_linha(linha, 1, self.hoje), [])

    def test_obrigatorios_vazios(self):
        alertas = V.validar_linha(V.linha_vazia(), 1, self.hoje)
        erros = _campos_com(alertas, V.NIVEL_ERRO)
        for campo in V.CAMPOS_OBRIGATORIOS:
            self.assertIn(campo, erros)

    def test_anomalia_telefone_como_cpf(self):
        linha = _linha(nome='Fulano', tipo_chave='telefone',
                       chave='54999887766', tipo_doc='CPF',
                       documento=TELEFONE_COMO_CPF, valor='100,00',
                       data='11/08/2026')
        alertas = V.validar_linha(linha, 1, self.hoje)
        self.assertIn('documento', _campos_com(alertas, V.NIVEL_ANOMALIA))

    def test_cpf_invalido_sem_cara_de_telefone(self):
        linha = _linha(nome='Fulano', tipo_chave='email', chave='a@b.com',
                       tipo_doc='CPF', documento=CPF_RUIM, valor='10',
                       data='11/08/2026')
        alertas = V.validar_linha(linha, 1, self.hoje)
        self.assertIn('documento', _campos_com(alertas, V.NIVEL_ERRO))
        self.assertEqual(_campos_com(alertas, V.NIVEL_ANOMALIA), set())

    def test_chave_email_diferente_do_cpf_nao_alerta(self):
        linha = _linha(nome='Fulano', tipo_chave='email',
                       chave='fulano@empresa.com', tipo_doc='CPF',
                       documento=CPF_OK, valor='10,00', data='11/08/2026')
        self.assertEqual(V.validar_linha(linha, 1, self.hoje), [])

    def test_chave_cpf_cnpj_divergente(self):
        linha = _linha(nome='Fulano', tipo_chave='cpf_cnpj', chave=CNPJ_OK,
                       tipo_doc='CPF', documento=CPF_OK, valor='10,00',
                       data='11/08/2026')
        alertas = V.validar_linha(linha, 1, self.hoje)
        self.assertIn('chave', _campos_com(alertas, V.NIVEL_ERRO))

    def test_telefone_sem_ddd(self):
        linha = _linha(nome='Fulano', tipo_chave='telefone', chave='999887766',
                       tipo_doc='CPF', documento=CPF_OK, valor='10,00',
                       data='11/08/2026')
        alertas = V.validar_linha(linha, 1, self.hoje)
        self.assertIn('chave', _campos_com(alertas, V.NIVEL_ERRO))

    def test_uuid_invalido(self):
        linha = _linha(nome='Fulano', tipo_chave='aleatoria', chave='abc-123',
                       tipo_doc='CPF', documento=CPF_OK, valor='10,00',
                       data='11/08/2026')
        alertas = V.validar_linha(linha, 1, self.hoje)
        self.assertIn('chave', _campos_com(alertas, V.NIVEL_ERRO))

    def test_valor_zero_negativo_e_casas(self):
        for valor in ('0,00', '-10,00', '10,555'):
            linha = _linha(nome='Fulano', tipo_chave='email', chave='a@b.com',
                           tipo_doc='CPF', documento=CPF_OK, valor=valor,
                           data='11/08/2026')
            alertas = V.validar_linha(linha, 1, self.hoje)
            self.assertIn('valor', _campos_com(alertas, V.NIVEL_ERRO),
                          'valor={}'.format(valor))

    def test_data_no_passado(self):
        linha = _linha(nome='Fulano', tipo_chave='email', chave='a@b.com',
                       tipo_doc='CPF', documento=CPF_OK, valor='10,00',
                       data='01/01/2020')
        alertas = V.validar_linha(linha, 1, self.hoje)
        self.assertIn('data', _campos_com(alertas, V.NIVEL_AVISO))

    def test_data_invalida(self):
        linha = _linha(nome='Fulano', tipo_chave='email', chave='a@b.com',
                       tipo_doc='CPF', documento=CPF_OK, valor='10,00',
                       data='45/13/2026')
        alertas = V.validar_linha(linha, 1, self.hoje)
        self.assertIn('data', _campos_com(alertas, V.NIVEL_ERRO))


class TestValidarTudo(unittest.TestCase):

    def test_chave_repetida(self):
        base = _linha(nome='Fulano', tipo_chave='email', chave='a@b.com',
                      tipo_doc='CPF', documento=CPF_OK, valor='10,00',
                      data='11/08/2026')
        alertas = V.validar_tudo([base, dict(base)], hoje=date(2026, 8, 10))
        self.assertTrue(any(a.linha == 2 and 'repetida' in a.mensagem
                            for a in alertas))

    def test_resumo(self):
        linhas = [_linha(valor='100,00'), _linha(valor='50,50')]
        qtd, total = V.resumo(linhas)
        self.assertEqual(qtd, 2)
        self.assertEqual(total, Decimal('150.50'))


if __name__ == '__main__':
    unittest.main(verbosity=2)
