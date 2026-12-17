# -*- coding: utf-8 -*-
"""
Gerador de arquivo remessa CNAB 240 - Pix em lote (forma de lancamento "45")
do Banco Inter Empresas (banco 077).

Segue o mesmo estilo de cnab400.py (gerador de boletos do mesmo banco, na
pasta pai): campos formatados por alfa()/num(), registros montados com
_Registro.campo(de, ate, valor) que confere a posicao e o tamanho de cada
pedaco, e render() que confere o total de 240 bytes.

Estrutura do arquivo (1 lote fixo por arquivo, como pede o algoritmo):
  1 Header de Arquivo (tipo 0)
  1 Header de Lote Pix (tipo 1, forma de lancamento "45")
  Para cada favorecido: Segmento A (tipo 3/A) + Segmento B (tipo 3/B)
  1 Trailer de Lote (tipo 5)
  1 Trailer de Arquivo (tipo 9)

Layout conferido posicao a posicao contra o "Manual CNAB 240 - Pagamentos"
(V1.21) baixado do Internet Banking PJ do Inter (secoes 4.1, 6.1, 6.2, 6.3,
6.4) - nao e mais so uma transcricao. Duas notas que sobreviveram a essa
conferencia:

  - "Tipo de servico" (posicao 10-11 do Header de Lote): "20" (Pagamento a
    Fornecedor) e "98" (Diversos) sao ambos codigos validos pela Nota 02 do
    manual - cfg['tipo_servico'] deixa a escolha configuravel, sem uma
    resposta unica certa.
  - O manual tem uma inconsistencia interna sobre o numero sequencial do
    arquivo: a secao 3.1 (nome do arquivo) diz "campo 111 a 117 do header",
    mas a tabela detalhada do Header de Arquivo (item 19, secao 4.1) diz
    posicao 158-163, 6 digitos. Seguimos a tabela detalhada (158-163) por
    ser mais especifica; o nome do arquivo usa 7 digitos do mesmo numero.
"""

import json
import os
import re
import sys
import unicodedata
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP

import validacoes as V

BANCO_COD = '077'
TAM_REGISTRO = 240

# Fixo pelo manual do Inter (Header de Arquivo e Header de Lote, posicao
# 53-58): NAO e a agencia real do cliente, e um codigo interno do banco para
# lote de pagamentos - por isso nao e configuravel por cfg.
AGENCIA_MANTENEDORA = '00001'
AGENCIA_DV = '9'

CONFIG_PADRAO = {
    'cnpj': '',
    'nome_empresa': '',
    'conta': '',
    'conta_dv': '',
    'rua': '',
    'numero': '',
    'complemento': '',
    'cidade': '',
    'cep': '',
    'uf': '',
    'tipo_servico': '20',
    'codigo_convenio': '001',
    'sequencial_arquivo': 1,
}

FORMA_INICIACAO = {
    'telefone': '01',
    'email': '02',
    'cpf_cnpj': '03',
    'aleatoria': '04',
}

INDICADOR_TIPO_DOC = {'CPF': '1', 'CNPJ': '2'}


# --------------------------------------------------------------------------- #
# Formatacao de campos
# --------------------------------------------------------------------------- #

_PERMITIDOS = re.compile(r'[^A-Z0-9 .,\-/()]')


def _sem_acento(valor):
    nfkd = unicodedata.normalize('NFKD', str(valor or ''))
    return ''.join(c for c in nfkd if not unicodedata.combining(c))


def alfa(valor, tam):
    """Campo alfanumerico: maiusculo, sem acentos, a esquerda, brancos a direita."""
    txt = _sem_acento(valor or '').upper()
    txt = _PERMITIDOS.sub(' ', txt)
    txt = re.sub(r'\s+', ' ', txt).strip()
    return txt[:tam].ljust(tam)


def campo_livre(valor, tam):
    """
    Como alfa(), mas SEM maiusculizar nem remover caracteres.

    Usado só nos campos que sao identificadores exatos e nao texto de
    exibicao: a propria chave Pix (e-mail e chave aleatoria sao
    case-sensitive na pratica) e o TX ID. Maiusculizar um e-mail ou
    remover o "+" de um telefone quebraria o pagamento.
    """
    txt = str(valor or '')
    return txt[:tam].ljust(tam)


def num(valor, tam):
    """Campo numerico: so digitos, a direita, zeros a esquerda."""
    digitos = re.sub(r'\D', '', str(valor or ''))
    if len(digitos) > tam:
        digitos = digitos[-tam:]
    return digitos.rjust(tam, '0')


def brancos(tam):
    return ' ' * tam


def zeros(tam):
    return '0' * tam


def data_cnab(d):
    return d.strftime('%d%m%Y') if d else zeros(8)


def hora_cnab(dt):
    return dt.strftime('%H%M%S') if dt else zeros(6)


def centavos(valor):
    """Decimal/str/float -> quantidade inteira de centavos (arredondado)."""
    if isinstance(valor, Decimal):
        dec = valor
    else:
        dec, _, _ = V.parse_valor(valor)
        if dec is None:
            dec = Decimal('0')
    q = dec.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    return int((q * 100).to_integral_value())


def cep_partes(cep):
    """CEP de 8 digitos -> (5 primeiros, 3 ultimos), conforme o layout do lote."""
    d = V.so_digitos(cep).rjust(8, '0')[:8]
    return d[:5], d[5:8]


# --------------------------------------------------------------------------- #
# Montagem de registros com validacao de posicao
# --------------------------------------------------------------------------- #

class _Registro:
    """
    Monta um registro de 240 bytes validando que cada campo ocupa exatamente
    o intervalo de posicoes do layout (1-based, inclusivo). Qualquer campo
    fora de posicao ou tamanho levanta erro na hora da geracao, em vez de
    produzir um arquivo desalinhado que o banco rejeitaria silenciosamente.
    """

    def __init__(self, descricao):
        self.descricao = descricao
        self._partes = []
        self._pos = 1

    def campo(self, de, ate, valor):
        if de != self._pos:
            raise ValueError(
                '{}: campo {}-{} deveria comecar em {}'.format(
                    self.descricao, de, ate, self._pos))
        tam = ate - de + 1
        if len(valor) != tam:
            raise ValueError(
                '{}: campo {}-{} com {} bytes, esperado {}'.format(
                    self.descricao, de, ate, len(valor), tam))
        self._partes.append(valor)
        self._pos = ate + 1
        return self

    def render(self):
        linha = ''.join(self._partes)
        if len(linha) != TAM_REGISTRO:
            raise ValueError(
                '{}: registro com {} bytes, esperado {}'.format(
                    self.descricao, len(linha), TAM_REGISTRO))
        return linha


# --------------------------------------------------------------------------- #
# Registros
# --------------------------------------------------------------------------- #

def _header_arquivo(cfg, sequencial, agora):
    r = _Registro('Header de Arquivo')
    r.campo(1, 3, BANCO_COD)
    r.campo(4, 7, num('0000', 4))
    r.campo(8, 8, '0')
    r.campo(9, 17, brancos(9))
    r.campo(18, 18, '2')
    r.campo(19, 32, num(cfg.get('cnpj'), 14))
    r.campo(33, 52, brancos(20))
    r.campo(53, 57, num(AGENCIA_MANTENEDORA, 5))
    r.campo(58, 58, AGENCIA_DV)
    r.campo(59, 70, num(cfg.get('conta'), 12))
    r.campo(71, 71, num(cfg.get('conta_dv'), 1))
    r.campo(72, 72, brancos(1))
    r.campo(73, 102, alfa(cfg.get('nome_empresa'), 30))
    r.campo(103, 132, alfa('BANCO INTER', 30))
    r.campo(133, 142, brancos(10))
    r.campo(143, 143, '1')
    r.campo(144, 151, data_cnab(agora.date() if isinstance(agora, datetime) else agora))
    r.campo(152, 157, hora_cnab(agora if isinstance(agora, datetime) else None))
    r.campo(158, 163, num(sequencial, 6))
    r.campo(164, 166, num('107', 3))
    r.campo(167, 171, num('01600', 5))
    r.campo(172, 191, brancos(20))
    r.campo(192, 211, brancos(20))
    r.campo(212, 240, brancos(29))
    return r.render()


def _header_lote(cfg, lote):
    cep5, cep3 = cep_partes(cfg.get('cep'))
    r = _Registro('Header de Lote')
    r.campo(1, 3, BANCO_COD)
    r.campo(4, 7, num(lote, 4))
    r.campo(8, 8, '1')
    r.campo(9, 9, 'C')
    r.campo(10, 11, num(cfg.get('tipo_servico') or '20', 2))
    r.campo(12, 13, '45')
    r.campo(14, 16, num('046', 3))
    r.campo(17, 17, brancos(1))
    r.campo(18, 18, '2')
    r.campo(19, 32, num(cfg.get('cnpj'), 14))
    r.campo(33, 52, brancos(20))
    r.campo(53, 57, num(AGENCIA_MANTENEDORA, 5))
    r.campo(58, 58, AGENCIA_DV)
    r.campo(59, 70, num(cfg.get('conta'), 12))
    r.campo(71, 71, num(cfg.get('conta_dv'), 1))
    r.campo(72, 72, brancos(1))
    r.campo(73, 102, alfa(cfg.get('nome_empresa'), 30))
    r.campo(103, 142, brancos(40))
    r.campo(143, 172, alfa(cfg.get('rua'), 30))
    r.campo(173, 177, num(cfg.get('numero'), 5))
    r.campo(178, 192, alfa(cfg.get('complemento'), 15))
    r.campo(193, 212, alfa(cfg.get('cidade'), 20))
    r.campo(213, 217, num(cep5, 5))
    r.campo(218, 220, alfa(cep3, 3))
    r.campo(221, 222, alfa(cfg.get('uf'), 2))
    r.campo(223, 230, brancos(8))
    r.campo(231, 240, brancos(10))
    return r.render()


def _chave_para_segmento_b(linha):
    """
    Confirmado no manual oficial (item 11 do Segmento B Pix): o campo Chave
    Pix (128-226) so e preenchido quando a forma de iniciacao e "01", "02"
    ou "04" - nos demais casos (03=cpf_cnpj, 05=dados bancarios) fica em
    branco, porque o favorecido ja e identificado pelo CPF/CNPJ do campo
    19-32 (item 08).
    """
    tipo = V.texto(linha.get('tipo_chave'))
    chave = V.texto(linha.get('chave'))
    if tipo == 'telefone':
        d = V.digitos_telefone(chave)
        return '+55' + d if d else ''
    if tipo in ('email', 'aleatoria'):
        return chave
    return ''  # cpf_cnpj (forma 03): favorecido identificado pelo campo 19-32


def _segmento_a(cfg, lote, seq, linha):
    data_pgto = V.parse_data(linha.get('data'))
    valor_c = centavos(linha.get('valor'))
    seu_numero = V.texto(linha.get('seu_numero'))
    nome = V.texto(linha.get('nome'))
    doc = V.so_digitos(linha.get('documento'))

    r = _Registro('Segmento A seq {}'.format(seq))
    r.campo(1, 3, BANCO_COD)
    r.campo(4, 7, num(lote, 4))
    r.campo(8, 8, '3')
    r.campo(9, 13, num(seq, 5))
    r.campo(14, 14, 'A')
    r.campo(15, 15, '0')
    r.campo(16, 17, '00')
    r.campo(18, 20, '000')
    r.campo(21, 42, zeros(22))          # dados bancarios do favorecido (so forma=05, nao suportado)
    r.campo(43, 43, brancos(1))
    r.campo(44, 73, alfa(nome, 30))     # [Favorecido] Nome (item 15)
    r.campo(74, 93, campo_livre(seu_numero, 20))
    r.campo(94, 101, data_cnab(data_pgto))
    r.campo(102, 104, 'BRL')
    r.campo(105, 119, zeros(15))
    r.campo(120, 134, num(valor_c, 15))
    r.campo(135, 154, brancos(20))
    r.campo(155, 177, zeros(23))        # datas/valor de retorno - nao usado na remessa
    r.campo(178, 191, num(doc, 14))     # [Identificacao do pagamento] CPF/CNPJ (item 24)
    r.campo(192, 199, zeros(8))         # ISPB do favorecido - so forma=05 (item 25)
    r.campo(200, 201, '01')             # tipo de conta - so relevante p/ forma=05 (item 26)
    r.campo(202, 230, brancos(29))
    r.campo(231, 240, brancos(10))
    return r.render()


def _segmento_b(cfg, lote, seq, linha):
    tipo_chave = V.texto(linha.get('tipo_chave'))
    forma = FORMA_INICIACAO.get(tipo_chave, '00')
    tipo_doc = V.texto(linha.get('tipo_doc'))
    indicador_doc = INDICADOR_TIPO_DOC.get(tipo_doc, '0')
    # Item 08 do manual: preencher so quando forma = "03" (cpf_cnpj) ou "05"
    # (dados bancarios) - nos demais casos o favorecido e identificado pela
    # chave Pix (128-226), nao pelo documento.
    doc = V.so_digitos(linha.get('documento')) if forma in ('03', '05') else ''
    chave = _chave_para_segmento_b(linha)

    r = _Registro('Segmento B seq {}'.format(seq))
    r.campo(1, 3, BANCO_COD)
    r.campo(4, 7, num(lote, 4))
    r.campo(8, 8, '3')
    r.campo(9, 13, num(seq, 5))
    r.campo(14, 14, 'B')
    r.campo(15, 17, alfa(forma, 3))  # campo Alfa de 3 posicoes; codigo tem 2 ("01 ", "02 ", ...)
    r.campo(18, 18, indicador_doc)
    r.campo(19, 32, num(doc, 14) if doc else zeros(14))
    r.campo(33, 67, brancos(35))
    r.campo(68, 127, brancos(60))
    r.campo(128, 226, campo_livre(chave, 99))
    r.campo(227, 232, brancos(6))
    r.campo(233, 240, zeros(8))
    return r.render()


def _trailer_lote(lote, qtd_registros, total_centavos):
    r = _Registro('Trailer de Lote')
    r.campo(1, 3, BANCO_COD)
    r.campo(4, 7, num(lote, 4))
    r.campo(8, 8, '5')
    r.campo(9, 17, brancos(9))
    r.campo(18, 23, num(qtd_registros, 6))
    r.campo(24, 41, num(total_centavos, 18))
    r.campo(42, 59, zeros(18))
    r.campo(60, 65, brancos(6))
    r.campo(66, 230, brancos(165))
    r.campo(231, 240, brancos(10))
    return r.render()


def _trailer_arquivo(qtd_lotes, qtd_registros):
    r = _Registro('Trailer de Arquivo')
    r.campo(1, 3, BANCO_COD)
    r.campo(4, 7, num('9999', 4))
    r.campo(8, 8, '9')
    r.campo(9, 17, brancos(9))
    r.campo(18, 23, num(qtd_lotes, 6))
    r.campo(24, 29, num(qtd_registros, 6))
    r.campo(30, 240, brancos(211))
    return r.render()


# --------------------------------------------------------------------------- #
# Configuracao da empresa (dados fixos do pagador)
# --------------------------------------------------------------------------- #

def _base_dir():
    """Pasta do .py/.exe - mesma logica de app_pix.caminho_log()."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def caminho_config_padrao():
    return os.path.join(_base_dir(), 'config_empresa.json')


def carregar_config(caminho=None):
    """Le config_empresa.json; devolve os padroes se o arquivo nao existir."""
    caminho = caminho or caminho_config_padrao()
    cfg = dict(CONFIG_PADRAO)
    if os.path.isfile(caminho):
        with open(caminho, 'r', encoding='utf-8') as f:
            cfg.update(json.load(f))
    return cfg


def salvar_config(cfg, caminho=None):
    caminho = caminho or caminho_config_padrao()
    dados = dict(CONFIG_PADRAO)
    dados.update(cfg)
    with open(caminho, 'w', encoding='utf-8') as f:
        json.dump(dados, f, ensure_ascii=False, indent=4)
    return caminho


# --------------------------------------------------------------------------- #
# API publica
# --------------------------------------------------------------------------- #

def nome_arquivo(numero_remessa, codigo='001'):
    """CI240_001_0000007.REM - codigo do convenio + sequencial de 7 digitos."""
    return 'CI240_{}_{}.REM'.format(codigo, num(numero_remessa, 7))


def validar_config(cfg):
    """Retorna lista de mensagens de erro nos dados fixos da empresa pagadora."""
    erros = []
    cnpj = V.so_digitos(cfg.get('cnpj'))
    if not cnpj:
        erros.append('CNPJ da empresa nao configurado.')
    elif not V.valida_cnpj(cnpj):
        erros.append('CNPJ da empresa ({}) tem digito verificador invalido.'
                      .format(cnpj))
    if not V.so_digitos(cfg.get('conta')):
        erros.append('Conta corrente da empresa nao configurada.')
    if not V.so_digitos(cfg.get('conta_dv')):
        erros.append('Digito verificador da conta nao configurado.')
    if not (cfg.get('nome_empresa') or '').strip():
        erros.append('Nome da empresa nao configurado.')
    if not (cfg.get('rua') or '').strip():
        erros.append('Endereco (rua) da empresa nao configurado.')
    if not (cfg.get('cidade') or '').strip():
        erros.append('Cidade da empresa nao configurada.')
    if not (cfg.get('uf') or '').strip():
        erros.append('UF da empresa nao configurada.')
    if not V.so_digitos(cfg.get('cep')):
        erros.append('CEP da empresa nao configurado.')
    return erros


def separar_validas(linhas, alertas):
    """
    Divide as linhas (formato validacoes.CAMPOS) em (validas, invalidas).

    Uma linha e invalida quando tem pelo menos um alerta de NIVEL_ERRO -
    e a unica coisa que a bloqueia de entrar no CNAB (aviso e anomalia sem
    erro associado nao bloqueiam; na pratica a anomalia sempre vem junto
    com um erro de documento, ver validacoes.validar_linha).
    """
    linhas_com_erro = {a.linha for a in alertas if a.nivel == V.NIVEL_ERRO}
    validas, invalidas = [], []
    for i, linha in enumerate(linhas, start=1):
        (invalidas if i in linhas_com_erro else validas).append((i, linha))
    return validas, invalidas


def exportar_alertas(caminho, linhas, alertas):
    """
    Grava um CSV (Linha, Nome, Valor problematico, Motivo) so com os alertas
    de NIVEL_ERRO - o motivo de cada linha ter ficado de fora do CNAB.
    """
    import csv
    linhas_map = {i: linha for i, linha in enumerate(linhas, start=1)}
    with open(caminho, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f, delimiter=';')
        w.writerow(['Linha', 'Nome', 'Valor problematico', 'Motivo'])
        for a in alertas:
            if a.nivel != V.NIVEL_ERRO:
                continue
            linha = linhas_map.get(a.linha, {})
            valor_problema = linha.get(a.campo, '')
            w.writerow([a.linha, linha.get('nome', ''), valor_problema,
                        a.mensagem])
    return caminho


def gerar_remessa(pagamentos, cfg, numero_remessa, data_gravacao=None):
    """
    Gera o conteudo do arquivo de remessa CNAB 240 - Pix em lote.

    pagamentos: lista de linhas ja validadas (sem NIVEL_ERRO), no formato de
                validacoes.CAMPOS (nome, tipo_chave, chave, tipo_doc,
                documento, valor, data, seu_numero).
    cfg:        dict com cnpj, agencia, conta, conta_dv, nome_empresa, rua,
                numero, complemento, cidade, cep, uf, tipo_servico.

    Retorna (conteudo, nome_arquivo, resumo). Linhas terminadas em CRLF, como
    no gerador de boletos (cnab400.py) do mesmo banco.
    """
    erros_cfg = validar_config(cfg)
    if erros_cfg:
        raise ValueError(' '.join(erros_cfg))
    if not pagamentos:
        raise ValueError('Nenhum pagamento valido para gerar a remessa.')

    agora = data_gravacao or datetime.now()
    lote = 1

    linhas_arquivo = [_header_arquivo(cfg, numero_remessa, agora),
                      _header_lote(cfg, lote)]

    seq = 0
    total = 0
    for pagamento in pagamentos:
        seq += 1
        linhas_arquivo.append(_segmento_a(cfg, lote, seq, pagamento))
        seq += 1
        linhas_arquivo.append(_segmento_b(cfg, lote, seq, pagamento))
        total += centavos(pagamento.get('valor'))

    qtd_registros_lote = 2 + len(pagamentos) * 2  # header + segmentos + trailer
    linhas_arquivo.append(_trailer_lote(lote, qtd_registros_lote, total))

    qtd_registros_arquivo = len(linhas_arquivo) + 1  # + trailer de arquivo
    linhas_arquivo.append(_trailer_arquivo(1, qtd_registros_arquivo))

    conteudo = '\r\n'.join(linhas_arquivo) + '\r\n'
    resumo = {
        'quantidade': len(pagamentos),
        'valor_total': Decimal(total) / 100,
        'sequencial': numero_remessa,
    }
    return conteudo, nome_arquivo(numero_remessa, cfg.get('codigo_convenio', '001')), resumo
