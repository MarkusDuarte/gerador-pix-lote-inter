# -*- coding: utf-8 -*-
"""
Testes do gerador de remessa CNAB 240 - Pix em lote.
Rodar:  python test_cnab240_pix.py     (ou pytest test_cnab240_pix.py)

O layout aqui foi conferido posicao a posicao contra o "Manual CNAB 240 -
Pagamentos" (V1.21) do proprio Inter, baixado do portal Internet Banking PJ
(secoes 4.1, 6.1, 6.2, 6.3, 6.4) - nao e mais so a transcricao original.

Nenhum CPF/CNPJ real aqui: os documentos foram gerados so para bater o
digito verificador (mesmos de test_validacoes.py).
"""

import os
import sys
import unittest
from datetime import datetime
from decimal import Decimal

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import cnab240_pix as C
import validacoes as V

CNPJ_EMPRESA = '11222333000181'   # DV valido
CPF_FAVORECIDO = '52998224725'    # DV valido
CNPJ_FAVORECIDO = '11222333000181'

CFG_OK = {
    'cnpj': CNPJ_EMPRESA,
    'conta': '1234567',
    'conta_dv': '9',
    'nome_empresa': 'EMPRESA EXEMPLO LTDA',
    'rua': 'RUA EXEMPLO',
    'numero': '100',
    'complemento': 'SALA 1',
    'cidade': 'SAO PAULO',
    'cep': '01310100',
    'uf': 'SP',
    'tipo_servico': '20',
    'codigo_convenio': '001',
}


def _linha(**kw):
    linha = V.linha_vazia()
    linha.update(nome='Fulano de Tal', tipo_chave='email', chave='fulano@ex.com',
                 tipo_doc='CPF', documento=CPF_FAVORECIDO, valor='150,00',
                 data='10/08/2026', seu_numero='REF1')
    linha.update(kw)
    return linha


class TestCamposBasicos(unittest.TestCase):

    def test_alfa(self):
        self.assertEqual(C.alfa('joão', 10), 'JOAO      ')
        self.assertEqual(C.alfa('12345678901234', 5), '12345')

    def test_campo_livre_preserva_caixa(self):
        self.assertEqual(C.campo_livre('Fulano@Ex.com', 20),
                         'Fulano@Ex.com'.ljust(20))

    def test_num(self):
        self.assertEqual(C.num('abc123', 6), '000123')
        self.assertEqual(C.num('1234567', 5), '34567')

    def test_centavos(self):
        self.assertEqual(C.centavos('150,00'), 15000)
        self.assertEqual(C.centavos(Decimal('1500.5')), 150050)

    def test_cep_partes(self):
        self.assertEqual(C.cep_partes('01310-100'), ('01310', '100'))


class TestRegistros(unittest.TestCase):

    agora = datetime(2026, 8, 10, 14, 30, 0)

    def test_header_arquivo_tamanho_e_campos_fixos(self):
        linha = C._header_arquivo(CFG_OK, 7, self.agora)
        self.assertEqual(len(linha), 240)
        self.assertEqual(linha[0:3], '077')
        self.assertEqual(linha[17:18], '2')
        self.assertEqual(linha[18:32], C.num(CNPJ_EMPRESA, 14))
        # agencia mantenedora (53-58) e fixa do Inter, nao vem de cfg
        self.assertEqual(linha[52:57], '00001')
        self.assertEqual(linha[57:58], '9')
        self.assertEqual(linha[157:163], '000007')
        self.assertEqual(linha[143:151], '10082026')

    def test_header_lote_tamanho_e_forma_lancamento(self):
        linha = C._header_lote(CFG_OK, 1)
        self.assertEqual(len(linha), 240)
        self.assertEqual(linha[11:13], '45')
        self.assertEqual(linha[9:11], '20')
        self.assertEqual(linha[52:57], '00001')  # agencia fixa, igual ao header de arquivo
        self.assertEqual(linha[57:58], '9')

    def test_segmento_a_campos(self):
        p = _linha(nome='Joao da Silva', documento=CPF_FAVORECIDO,
                   valor='1500,00', data='25/12/2026', seu_numero='NF42')
        linha = C._segmento_a(CFG_OK, 1, 1, p)
        self.assertEqual(len(linha), 240)
        self.assertEqual(linha[13], 'A')
        self.assertEqual(linha[93:101], '25122026')
        self.assertEqual(linha[119:134], C.num(150000, 15))
        # item 15 do manual: [Favorecido] Nome, 44-73
        self.assertEqual(linha[43:73], C.alfa('Joao da Silva', 30))
        # "seu numero", 74-93
        self.assertTrue(linha[73:93].startswith('NF42'))
        # item 24 do manual: [Identificacao do pagamento] CPF/CNPJ, 178-191
        self.assertEqual(linha[177:191], C.num(CPF_FAVORECIDO, 14))
        # o resto da faixa 192-230 (ISPB + tipo de conta + branco) nao pode
        # conter o "00010" que a transcricao original tinha por engano
        self.assertNotIn('00010', linha[191:230])

    def test_segmento_b_email(self):
        p = _linha(tipo_chave='email', chave='fulano@ex.com', tipo_doc='CPF',
                   documento=CPF_FAVORECIDO)
        linha = C._segmento_b(CFG_OK, 1, 2, p)
        self.assertEqual(len(linha), 240)
        self.assertEqual(linha[13], 'B')
        self.assertEqual(linha[14:17], '02 ')         # forma = email (campo Alfa de 3)
        self.assertEqual(linha[17], '1')               # CPF
        # item 08: CPF/CNPJ (19-32) so p/ forma 03/05 - email fica zerado
        self.assertEqual(linha[18:32], C.zeros(14))
        self.assertTrue(linha[127:226].startswith('fulano@ex.com'))

    def test_segmento_b_cpf_cnpj(self):
        p = _linha(tipo_chave='cpf_cnpj', chave=CPF_FAVORECIDO, tipo_doc='CPF',
                   documento=CPF_FAVORECIDO)
        linha = C._segmento_b(CFG_OK, 1, 2, p)
        self.assertEqual(linha[14:17], '03 ')
        self.assertEqual(linha[18:32], C.num(CPF_FAVORECIDO, 14))
        # item 11 do manual: chave Pix so p/ forma 01/02/04 - cpf_cnpj fica em branco
        self.assertEqual(linha[127:226], C.brancos(99))

    def test_segmento_b_telefone_com_ddi(self):
        p = _linha(tipo_chave='telefone', chave='(54) 99988-7766',
                   tipo_doc='CPF', documento=CPF_FAVORECIDO)
        linha = C._segmento_b(CFG_OK, 1, 2, p)
        self.assertEqual(linha[14:17], '01 ')
        self.assertEqual(linha[18:32], C.zeros(14))
        self.assertTrue(linha[127:226].startswith('+5554999887766'))

    def test_segmento_b_aleatoria(self):
        uuid = '123e4567-e89b-12d3-a456-426614174000'
        p = _linha(tipo_chave='aleatoria', chave=uuid, tipo_doc='CNPJ',
                   documento=CNPJ_FAVORECIDO)
        linha = C._segmento_b(CFG_OK, 1, 2, p)
        self.assertEqual(linha[14:17], '04 ')
        self.assertEqual(linha[17], '2')               # CNPJ
        self.assertEqual(linha[18:32], C.zeros(14))
        self.assertTrue(linha[127:226].startswith(uuid))

    def test_trailer_lote_e_arquivo(self):
        tl = C._trailer_lote(1, 6, 300000)
        self.assertEqual(len(tl), 240)
        self.assertEqual(tl[17:23], '000006')
        self.assertEqual(tl[23:41], C.num(300000, 18))

        ta = C._trailer_arquivo(1, 8)
        self.assertEqual(len(ta), 240)
        self.assertEqual(ta[3:7], '9999')
        self.assertEqual(ta[17:23], '000001')
        self.assertEqual(ta[23:29], '000008')


class TestValidarConfig(unittest.TestCase):

    def test_config_ok(self):
        self.assertEqual(C.validar_config(CFG_OK), [])

    def test_config_incompleta(self):
        erros = C.validar_config({})
        self.assertTrue(erros)

    def test_cnpj_invalido(self):
        cfg = dict(CFG_OK, cnpj='11222333000182')
        erros = C.validar_config(cfg)
        self.assertTrue(any('digito verificador' in e for e in erros))


class TestSepararValidas(unittest.TestCase):

    def test_linha_com_erro_fica_de_fora(self):
        boa = _linha()
        ruim = _linha(nome='')  # nome obrigatorio vazio -> NIVEL_ERRO
        linhas = [boa, ruim]
        alertas = V.validar_tudo(linhas)
        validas, invalidas = C.separar_validas(linhas, alertas)
        self.assertEqual([i for i, _ in validas], [1])
        self.assertEqual([i for i, _ in invalidas], [2])


class TestGerarRemessa(unittest.TestCase):

    def test_arquivo_completo(self):
        p1 = _linha(nome='Fulano', tipo_chave='email', chave='fulano@ex.com',
                    tipo_doc='CPF', documento=CPF_FAVORECIDO, valor='150,00')
        p2 = _linha(nome='Empresa X', tipo_chave='cpf_cnpj',
                    chave=CNPJ_FAVORECIDO, tipo_doc='CNPJ',
                    documento=CNPJ_FAVORECIDO, valor='2500,50')
        conteudo, nome_arq, resumo = C.gerar_remessa([p1, p2], CFG_OK, 7,
                                                      datetime(2026, 8, 10, 9, 0))
        linhas = conteudo.split('\r\n')[:-1]  # ultimo elemento e '' (CRLF final)
        self.assertEqual(len(linhas), 8)       # header arq + header lote + 2*(A+B) + trailer lote + trailer arq
        for l in linhas:
            self.assertEqual(len(l), 240)
        self.assertEqual(nome_arq, 'CI240_001_0000007.REM')
        self.assertEqual(resumo['quantidade'], 2)
        self.assertEqual(resumo['valor_total'], Decimal('2650.50'))
        # nome do favorecido aparece no Segmento A de cada pagamento
        self.assertTrue(linhas[2][43:73].startswith('FULANO'))
        self.assertTrue(linhas[4][43:73].startswith('EMPRESA X'))
        # trailer de lote: 2 (header+trailer) + 4 (2 pagamentos * 2 segmentos) = 6
        self.assertEqual(linhas[-2][17:23], '000006')
        # trailer de arquivo: total de registros = 8
        self.assertEqual(linhas[-1][23:29], '000008')

    def test_sem_pagamentos_levanta_erro(self):
        with self.assertRaises(ValueError):
            C.gerar_remessa([], CFG_OK, 1)

    def test_config_invalida_levanta_erro(self):
        with self.assertRaises(ValueError):
            C.gerar_remessa([_linha()], {}, 1)


class TestConfigArquivo(unittest.TestCase):

    def test_salvar_e_carregar(self):
        import tempfile
        caminho = os.path.join(tempfile.gettempdir(), 'teste_config_cnab240.json')
        try:
            C.salvar_config(CFG_OK, caminho)
            lido = C.carregar_config(caminho)
            self.assertEqual(lido['cnpj'], CNPJ_EMPRESA)
            self.assertEqual(lido['nome_empresa'], 'EMPRESA EXEMPLO LTDA')
        finally:
            if os.path.exists(caminho):
                os.remove(caminho)

    def test_carregar_sem_arquivo_devolve_padrao(self):
        cfg = C.carregar_config('C:/caminho/que/nao/existe.json')
        self.assertEqual(cfg['cnpj'], '')


if __name__ == '__main__':
    unittest.main(verbosity=2)
