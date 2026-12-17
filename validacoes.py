# -*- coding: utf-8 -*-
"""
Validacoes e normalizacoes para a planilha de Pix em lote do Banco Inter.

Este modulo NAO importa Tkinter nem openpyxl: sao funcoes puras, faceis de
testar isoladamente (ver test_validacoes.py).
"""

import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

# --------------------------------------------------------------------------- #
# Dominios fixos exigidos pelo Inter
# --------------------------------------------------------------------------- #

CABECALHOS = [
    'Nome do favorecido (obrigatorio)',
    'Tipo de chave Pix',
    'Chave Pix',
    'Tipo doc favorecido',
    'CPF/CNPJ do favorecido (so numeros)',
    'Valor (R$)',
    'Data pagamento (DD/MM/AAAA)',
    'Seu numero (opcional)',
]

TIPOS_CHAVE = ('telefone', 'email', 'cpf_cnpj', 'aleatoria')
TIPOS_DOC = ('CPF', 'CNPJ')

# Ordem interna dos campos (mesma ordem das colunas de saida)
CAMPOS = ['nome', 'tipo_chave', 'chave', 'tipo_doc',
          'documento', 'valor', 'data', 'seu_numero']

ROTULOS = {
    'nome': 'Nome do favorecido',
    'tipo_chave': 'Tipo de chave Pix',
    'chave': 'Chave Pix',
    'tipo_doc': 'Tipo doc favorecido',
    'documento': 'CPF/CNPJ',
    'valor': 'Valor (R$)',
    'data': 'Data pagamento',
    'seu_numero': 'Seu numero',
}

CAMPOS_OBRIGATORIOS = ['nome', 'tipo_chave', 'chave',
                       'tipo_doc', 'documento', 'valor', 'data']

# DDDs em uso no Brasil
DDDS_VALIDOS = {
    '11', '12', '13', '14', '15', '16', '17', '18', '19',
    '21', '22', '24', '27', '28',
    '31', '32', '33', '34', '35', '37', '38',
    '41', '42', '43', '44', '45', '46', '47', '48', '49',
    '51', '53', '54', '55',
    '61', '62', '63', '64', '65', '66', '67', '68', '69',
    '71', '73', '74', '75', '77', '79',
    '81', '82', '83', '84', '85', '86', '87', '88', '89',
    '91', '92', '93', '94', '95', '96', '97', '98', '99',
}

RE_EMAIL = re.compile(r'^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$')
RE_UUID = re.compile(
    r'^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-'
    r'[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$')

NIVEL_ERRO = 'erro'
NIVEL_ANOMALIA = 'anomalia'
NIVEL_AVISO = 'aviso'

# A anomalia vem antes do erro de proposito: um CPF que na verdade e telefone
# passa despercebido justamente porque o erro de DV "explica" o problema.
# Ela precisa dominar a cor da linha e o topo da lista de revisao.
ORDEM_NIVEL = {NIVEL_ANOMALIA: 0, NIVEL_ERRO: 1, NIVEL_AVISO: 2}


@dataclass
class Alerta:
    """Um problema encontrado em uma linha. Nunca bloqueia a geracao."""
    linha: int          # numero da linha na tabela consolidada (1 = primeira)
    campo: str          # chave em CAMPOS
    nivel: str          # NIVEL_ERRO | NIVEL_ANOMALIA | NIVEL_AVISO
    mensagem: str

    @property
    def rotulo_campo(self):
        return ROTULOS.get(self.campo, self.campo)


@dataclass
class Correcao:
    """Algo que o app ajustou sozinho, registrado para auditoria."""
    linha: int
    campo: str
    de: str
    para: str
    motivo: str


# --------------------------------------------------------------------------- #
# Utilitarios basicos
# --------------------------------------------------------------------------- #

def texto(valor):
    """Converte qualquer coisa vinda de planilha em str limpa (sem 'nan')."""
    if valor is None:
        return ''
    if isinstance(valor, float) and valor != valor:      # NaN
        return ''
    s = str(valor).strip()
    if s.lower() in ('nan', 'nat', 'none', '<na>'):
        return ''
    return s


def so_digitos(valor):
    return re.sub(r'\D', '', texto(valor))


def sem_acento(valor):
    s = unicodedata.normalize('NFKD', texto(valor))
    return ''.join(c for c in s if not unicodedata.combining(c))


def normaliza_espacos(valor):
    """Remove espacos nas pontas e colapsa espacos duplicados internos."""
    return re.sub(r'\s+', ' ', texto(valor)).strip()


# --------------------------------------------------------------------------- #
# CPF / CNPJ
# --------------------------------------------------------------------------- #

def valida_cpf(valor):
    """True se o CPF tem 11 digitos e digitos verificadores corretos."""
    d = so_digitos(valor)
    if len(d) != 11 or d == d[0] * 11:
        return False
    for pos in (9, 10):
        peso = pos + 1
        soma = sum(int(d[i]) * (peso - i) for i in range(pos))
        resto = (soma * 10) % 11
        dv = 0 if resto == 10 else resto
        if dv != int(d[pos]):
            return False
    return True


def valida_cnpj(valor):
    """True se o CNPJ tem 14 digitos e digitos verificadores corretos."""
    d = so_digitos(valor)
    if len(d) != 14 or d == d[0] * 14:
        return False
    pesos1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    pesos2 = [6] + pesos1
    for pesos, pos in ((pesos1, 12), (pesos2, 13)):
        soma = sum(int(d[i]) * pesos[i] for i in range(pos))
        resto = soma % 11
        dv = 0 if resto < 2 else 11 - resto
        if dv != int(d[pos]):
            return False
    return True


def valida_documento(valor, tipo_doc):
    if tipo_doc == 'CPF':
        return valida_cpf(valor)
    if tipo_doc == 'CNPJ':
        return valida_cnpj(valor)
    return False


def formata_documento(valor):
    """Formatacao apenas para exibicao na tela (o arquivo sai so com digitos)."""
    d = so_digitos(valor)
    if len(d) == 11:
        return '{}.{}.{}-{}'.format(d[:3], d[3:6], d[6:9], d[9:])
    if len(d) == 14:
        return '{}.{}.{}/{}-{}'.format(d[:2], d[2:5], d[5:8], d[8:12], d[12:])
    return d


# --------------------------------------------------------------------------- #
# Telefone
# --------------------------------------------------------------------------- #

def digitos_telefone(valor):
    """Remove o prefixo internacional 55, se houver, e devolve so os digitos."""
    d = so_digitos(valor)
    if len(d) in (12, 13) and d.startswith('55'):
        d = d[2:]
    return d


def valida_telefone(valor):
    """Telefone completo: DDD valido + 8 ou 9 digitos de numero."""
    d = digitos_telefone(valor)
    if len(d) not in (10, 11):
        return False
    if d[:2] not in DDDS_VALIDOS:
        return False
    if len(d) == 11 and d[2] != '9':
        return False
    return True


def parece_telefone(valor):
    """
    Heuristica da anomalia mais perigosa: 11 digitos comecando com DDD valido.
    Um CPF real tambem pode cair aqui, por isso so vira alerta quando o
    digito verificador de CPF falha.
    """
    d = so_digitos(valor)
    return len(d) == 11 and d[:2] in DDDS_VALIDOS


# --------------------------------------------------------------------------- #
# Chave Pix
# --------------------------------------------------------------------------- #

def valida_email(valor):
    return bool(RE_EMAIL.match(texto(valor)))


def valida_uuid(valor):
    return bool(RE_UUID.match(texto(valor)))


def infere_tipo_chave(chave, documento=''):
    """Deduz o tipo da chave a partir do conteudo. '' quando nao da pra saber."""
    c = texto(chave)
    if not c:
        return ''
    if valida_uuid(c):
        return 'aleatoria'
    if '@' in c:
        return 'email'
    d = so_digitos(c)
    doc = so_digitos(documento)
    if d and doc and d == doc:
        return 'cpf_cnpj'
    if len(d) == 14 and valida_cnpj(d):
        return 'cpf_cnpj'
    if valida_telefone(c):
        # CPF valido de 11 digitos que tambem parece telefone: fica como cpf_cnpj
        if len(d) == 11 and valida_cpf(d):
            return 'cpf_cnpj'
        return 'telefone'
    if len(d) == 11 and valida_cpf(d):
        return 'cpf_cnpj'
    return ''


def infere_tipo_doc(documento):
    d = so_digitos(documento)
    if len(d) == 14:
        return 'CNPJ'
    if len(d) == 11:
        return 'CPF'
    return ''


# --------------------------------------------------------------------------- #
# Valor
# --------------------------------------------------------------------------- #

def parse_valor(valor):
    """
    Aceita 150, '150', '150,00', '1.500,00', '1,500.00', 'R$ 150,00'.

    Retorna (Decimal | None, casas_decimais | None, observacao | '').
    'observacao' explica interpretacoes ambiguas (vira Correcao no relatorio).
    """
    if valor is None:
        return None, None, ''
    if isinstance(valor, Decimal):
        s = format(valor, 'f')
    elif isinstance(valor, (int, float)):
        if isinstance(valor, float) and valor != valor:
            return None, None, ''
        s = repr(float(valor)) if isinstance(valor, float) else str(valor)
    else:
        s = texto(valor)

    s = s.replace('\xa0', ' ').strip()
    s = re.sub(r'(?i)^r\$', '', s).strip()
    s = s.replace(' ', '')
    if not s:
        return None, None, ''

    negativo = s.startswith('-')
    s = s.lstrip('+-')
    if not re.fullmatch(r'[\d.,]+', s or ''):
        return None, None, ''

    obs = ''
    tem_virgula = ',' in s
    tem_ponto = '.' in s

    if tem_virgula and tem_ponto:
        # o separador decimal e o que aparece por ultimo
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif tem_virgula:
        if s.count(',') > 1:
            s = s.replace(',', '')
            obs = 'virgulas tratadas como separador de milhar'
        else:
            s = s.replace(',', '.')
    elif tem_ponto:
        if s.count('.') > 1:
            s = s.replace('.', '')
            obs = 'pontos tratados como separador de milhar'
        else:
            inteiro, _, dec = s.partition('.')
            if len(dec) == 3 and inteiro:
                # "1.500" em planilha brasileira quase sempre e 1500
                s = inteiro + dec
                obs = '"{}" interpretado como {}'.format(
                    inteiro + '.' + dec, s)

    try:
        dec = Decimal(s)
    except InvalidOperation:
        return None, None, ''
    if negativo:
        dec = -dec

    expo = dec.as_tuple().exponent
    casas = -expo if isinstance(expo, int) and expo < 0 else 0
    return dec, casas, obs


def formata_valor_texto(dec):
    """Decimal -> '1500,00' (formato texto aceito pelo Inter)."""
    if dec is None:
        return ''
    q = dec.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    return '{:.2f}'.format(q).replace('.', ',')


def formata_valor_bruto(dec):
    """Como formata_valor_texto, mas sem arredondar (preserva 3+ casas)."""
    if dec is None:
        return ''
    return format(dec, 'f').replace('.', ',')


def formata_valor_exibicao(valor):
    """Texto para a tabela da tela: casas extras continuam visiveis."""
    dec, casas, _ = parse_valor(valor)
    if dec is None:
        return texto(valor)
    if casas and casas > 2:
        return formata_valor_bruto(dec)
    return formata_valor_texto(dec)


# --------------------------------------------------------------------------- #
# Data
# --------------------------------------------------------------------------- #

_FORMATOS_DATA = ('%d/%m/%Y', '%d-%m-%Y', '%d.%m.%Y', '%Y-%m-%d', '%Y/%m/%d',
                  '%d/%m/%y', '%d%m%Y')


def parse_data(valor):
    """Aceita str em varios formatos, date/datetime e serial do Excel."""
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor

    s = texto(valor)
    if not s:
        return None

    # datetime serializado ("2026-08-10 00:00:00")
    s = s.split(' ')[0].split('T')[0]

    for fmt in _FORMATOS_DATA:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue

    # serial do Excel (base 1899-12-30)
    if re.fullmatch(r'\d{5}(\.\d+)?', s):
        try:
            n = int(float(s))
            if 20000 <= n <= 80000:
                return date(1899, 12, 30) + timedelta(days=n)
        except (ValueError, OverflowError):
            pass
    return None


def formata_data(d):
    return d.strftime('%d/%m/%Y') if d else ''


# --------------------------------------------------------------------------- #
# Normalizacao de uma linha
# --------------------------------------------------------------------------- #

def linha_vazia():
    return {c: '' for c in CAMPOS}


def normalizar_linha(linha, numero=0):
    """
    Devolve (linha_normalizada, [Correcao]).

    Ajustes automaticos: espacos, digitos do documento, tipo em caixa correta,
    data para DD/MM/AAAA, valor para decimal com 2 casas, limpeza de ';' no
    campo "Seu numero".
    """
    orig = {c: texto(linha.get(c, '')) for c in CAMPOS}
    nova = dict(orig)
    correcoes = []

    def registrar(campo, motivo):
        if nova[campo] != orig[campo]:
            correcoes.append(Correcao(numero, ROTULOS[campo],
                                      orig[campo], nova[campo], motivo))

    nova['nome'] = normaliza_espacos(orig['nome'])
    registrar('nome', 'espacos duplicados/extremidades removidos')

    tc = sem_acento(orig['tipo_chave']).strip().lower().replace(' ', '_')
    tc = {'cpf': 'cpf_cnpj', 'cnpj': 'cpf_cnpj', 'cpf/cnpj': 'cpf_cnpj',
          'cpf_cnpj': 'cpf_cnpj', 'documento': 'cpf_cnpj',
          'e-mail': 'email', 'e_mail': 'email', 'email': 'email',
          'celular': 'telefone', 'fone': 'telefone', 'telefone': 'telefone',
          'aleatoria': 'aleatoria', 'aleatorio': 'aleatoria',
          'chave_aleatoria': 'aleatoria', 'evp': 'aleatoria'}.get(tc, tc)
    nova['tipo_chave'] = tc if tc in TIPOS_CHAVE else ''
    if orig['tipo_chave'] and not nova['tipo_chave']:
        nova['tipo_chave'] = ''
    registrar('tipo_chave', 'padronizado para o dominio do Inter')

    nova['chave'] = normaliza_espacos(orig['chave'])
    if nova['tipo_chave'] == 'email':
        nova['chave'] = nova['chave'].lower()
    registrar('chave', 'espacos removidos')

    td = sem_acento(orig['tipo_doc']).strip().upper()
    td = {'CPF': 'CPF', 'CNPJ': 'CNPJ', 'F': 'CPF', 'J': 'CNPJ',
          'FISICA': 'CPF', 'PESSOA FISICA': 'CPF', 'PF': 'CPF',
          'JURIDICA': 'CNPJ', 'PESSOA JURIDICA': 'CNPJ', 'PJ': 'CNPJ'}.get(td, td)
    nova['tipo_doc'] = td if td in TIPOS_DOC else ''
    registrar('tipo_doc', 'padronizado para CPF/CNPJ')

    nova['documento'] = so_digitos(orig['documento'])
    registrar('documento', 'mantidos apenas os digitos')

    dec, casas, obs = parse_valor(orig['valor'])
    if dec is not None:
        if casas and casas > 2:
            # nao arredonda aqui: o painel de revisao precisa acusar as casas
            # extras para o usuario decidir o que fazer.
            nova['valor'] = formata_valor_bruto(dec)
            motivo = ('separadores normalizados - ATENCAO: {} casas decimais, '
                      'o Inter aceita no maximo 2'.format(casas))
        else:
            nova['valor'] = formata_valor_texto(dec)
            motivo = 'valor normalizado'
        if obs:
            motivo += ' (' + obs + ')'
        if nova['valor'] != orig['valor']:
            correcoes.append(Correcao(numero, ROTULOS['valor'],
                                      orig['valor'], nova['valor'], motivo))
    else:
        nova['valor'] = orig['valor']

    d = parse_data(orig['data'])
    if d:
        nova['data'] = formata_data(d)
        registrar('data', 'data convertida para DD/MM/AAAA')
    else:
        nova['data'] = orig['data']

    sn = texto(orig['seu_numero']).replace(';', '').replace(' ', '')
    nova['seu_numero'] = sn
    registrar('seu_numero', '";" e espacos removidos')

    return nova, correcoes


def inferir_campos_faltantes(linha, numero=0):
    """Preenche tipo_doc e tipo_chave quando a planilha bruta nao os trouxe."""
    nova = dict(linha)
    correcoes = []

    if not texto(nova.get('tipo_doc')) and texto(nova.get('documento')):
        inferido = infere_tipo_doc(nova['documento'])
        if inferido:
            nova['tipo_doc'] = inferido
            correcoes.append(Correcao(
                numero, ROTULOS['tipo_doc'], '(vazio)', inferido,
                'deduzido pelo tamanho do documento'))

    if not texto(nova.get('tipo_chave')) and texto(nova.get('chave')):
        inferido = infere_tipo_chave(nova['chave'], nova.get('documento', ''))
        if inferido:
            nova['tipo_chave'] = inferido
            correcoes.append(Correcao(
                numero, ROTULOS['tipo_chave'], '(vazio)', inferido,
                'deduzido pelo formato da chave'))

    return nova, correcoes


# --------------------------------------------------------------------------- #
# Validacao de uma linha
# --------------------------------------------------------------------------- #

def validar_linha(linha, numero, hoje=None):
    """
    Roda todas as verificacoes de uma linha ja normalizada.
    Retorna lista de Alerta. Nada aqui bloqueia a geracao do arquivo.
    """
    hoje = hoje or date.today()
    a = []

    def add(campo, nivel, msg):
        a.append(Alerta(numero, campo, nivel, msg))

    nome = texto(linha.get('nome'))
    tipo_chave = texto(linha.get('tipo_chave'))
    chave = texto(linha.get('chave'))
    tipo_doc = texto(linha.get('tipo_doc'))
    doc = so_digitos(linha.get('documento'))

    # 5. obrigatorios vazios --------------------------------------------------
    for campo in CAMPOS_OBRIGATORIOS:
        if not texto(linha.get(campo)):
            add(campo, NIVEL_ERRO,
                '{} esta vazio e e obrigatorio.'.format(ROTULOS[campo]))

    # 8. nome -----------------------------------------------------------------
    if nome and nome != normaliza_espacos(nome):
        add('nome', NIVEL_AVISO, 'Nome tem espacos sobrando.')
    if nome and len(nome) < 3:
        add('nome', NIVEL_AVISO, 'Nome muito curto ("{}").'.format(nome))

    # dominios ----------------------------------------------------------------
    if tipo_chave and tipo_chave not in TIPOS_CHAVE:
        add('tipo_chave', NIVEL_ERRO,
            'Tipo de chave "{}" invalido. Use telefone, email, cpf_cnpj ou '
            'aleatoria.'.format(tipo_chave))
    if tipo_doc and tipo_doc not in TIPOS_DOC:
        add('tipo_doc', NIVEL_ERRO,
            'Tipo doc "{}" invalido. Use CPF ou CNPJ.'.format(tipo_doc))

    # 1/2. digito verificador --------------------------------------------------
    doc_valido = None
    if doc and tipo_doc in TIPOS_DOC:
        esperado = 11 if tipo_doc == 'CPF' else 14
        if len(doc) != esperado:
            add('documento', NIVEL_ERRO,
                '{} deveria ter {} digitos, tem {} ("{}").'.format(
                    tipo_doc, esperado, len(doc), doc))
            doc_valido = False
        else:
            doc_valido = valida_documento(doc, tipo_doc)
            if not doc_valido:
                add('documento', NIVEL_ERRO,
                    '{} {} tem digito verificador invalido.'.format(
                        tipo_doc, formata_documento(doc)))
    elif doc and not tipo_doc:
        if len(doc) not in (11, 14):
            add('documento', NIVEL_ERRO,
                'Documento com {} digitos: nao e CPF (11) nem CNPJ (14).'
                .format(len(doc)))

    # 3. anomalia telefone-como-CPF -------------------------------------------
    if tipo_doc == 'CPF' and doc_valido is False and parece_telefone(doc):
        add('documento', NIVEL_ANOMALIA,
            'PARECE TELEFONE, NAO CPF: "{}" tem 11 digitos, comeca com DDD {} '
            'e o digito verificador de CPF nao fecha. Confira o cadastro.'
            .format(doc, doc[:2]))

    # 4. coerencia chave x tipo ------------------------------------------------
    if tipo_chave == 'cpf_cnpj' and chave:
        dchave = so_digitos(chave)
        if not dchave:
            add('chave', NIVEL_ERRO,
                'Tipo "cpf_cnpj" mas a chave nao tem digitos.')
        elif doc and dchave != doc:
            add('chave', NIVEL_ERRO,
                'Tipo "cpf_cnpj": a chave ({}) tem que ser igual ao CPF/CNPJ '
                'informado ({}).'.format(dchave, doc))
        elif not doc:
            add('chave', NIVEL_AVISO,
                'Tipo "cpf_cnpj" sem CPF/CNPJ preenchido para comparar.')
        elif len(dchave) not in (11, 14):
            add('chave', NIVEL_ERRO,
                'Chave cpf_cnpj com {} digitos.'.format(len(dchave)))

    elif tipo_chave == 'telefone' and chave:
        dt = digitos_telefone(chave)
        if not dt.isdigit() or not dt:
            add('chave', NIVEL_ERRO, 'Chave de telefone sem digitos.')
        elif len(dt) in (8, 9):
            add('chave', NIVEL_ERRO,
                'Telefone "{}" sem DDD. Informe DDD + numero.'.format(chave))
        elif len(dt) not in (10, 11):
            add('chave', NIVEL_ERRO,
                'Telefone "{}" tem {} digitos; esperado 10 ou 11 (com DDD).'
                .format(chave, len(dt)))
        elif dt[:2] not in DDDS_VALIDOS:
            add('chave', NIVEL_ERRO,
                'DDD "{}" nao existe no telefone "{}".'.format(dt[:2], chave))
        elif len(dt) == 11 and dt[2] != '9':
            add('chave', NIVEL_AVISO,
                'Celular de 11 digitos normalmente comeca com 9 apos o DDD '
                '("{}").'.format(chave))

    elif tipo_chave == 'email' and chave:
        if not valida_email(chave):
            add('chave', NIVEL_ERRO,
                'E-mail "{}" nao tem formato valido.'.format(chave))

    elif tipo_chave == 'aleatoria' and chave:
        if not valida_uuid(chave):
            add('chave', NIVEL_ERRO,
                'Chave aleatoria "{}" nao esta no formato UUID '
                '(36 caracteres com hifens).'.format(chave))

    # 7. valor -----------------------------------------------------------------
    bruto_valor = texto(linha.get('valor'))
    if bruto_valor:
        dec, casas, _ = parse_valor(bruto_valor)
        if dec is None:
            add('valor', NIVEL_ERRO,
                'Valor "{}" nao e um numero.'.format(bruto_valor))
        else:
            if dec == 0:
                add('valor', NIVEL_ERRO, 'Valor igual a zero.')
            elif dec < 0:
                add('valor', NIVEL_ERRO,
                    'Valor negativo ({}).'.format(formata_valor_texto(dec)))
            if casas and casas > 2:
                add('valor', NIVEL_ERRO,
                    'Valor "{}" tem {} casas decimais; o Inter aceita no '
                    'maximo 2.'.format(bruto_valor, casas))

    # 6. data ------------------------------------------------------------------
    bruto_data = texto(linha.get('data'))
    if bruto_data:
        d = parse_data(bruto_data)
        if d is None:
            add('data', NIVEL_ERRO,
                'Data "{}" invalida. Use DD/MM/AAAA.'.format(bruto_data))
        else:
            if formata_data(d) != bruto_data:
                add('data', NIVEL_AVISO,
                    'Data "{}" sera gravada como {}.'.format(
                        bruto_data, formata_data(d)))
            if d < hoje:
                add('data', NIVEL_AVISO,
                    'Data {} esta no passado (hoje e {}).'.format(
                        formata_data(d), formata_data(hoje)))

    # seu numero ---------------------------------------------------------------
    sn = texto(linha.get('seu_numero'))
    if ';' in sn or ' ' in sn:
        add('seu_numero', NIVEL_AVISO,
            '"Seu numero" tem ";" ou espaco; sera limpo na geracao.')
    if len(sn) > 30:
        add('seu_numero', NIVEL_AVISO,
            '"Seu numero" tem {} caracteres, pode ser truncado.'.format(len(sn)))

    return a


def validar_tudo(linhas, hoje=None):
    """Valida a tabela inteira e ainda avisa sobre chaves Pix repetidas."""
    hoje = hoje or date.today()
    alertas = []
    for i, linha in enumerate(linhas, start=1):
        alertas.extend(validar_linha(linha, i, hoje))

    vistas = {}
    for i, linha in enumerate(linhas, start=1):
        chave = texto(linha.get('chave')).lower()
        if not chave:
            continue
        if chave in vistas:
            alertas.append(Alerta(
                i, 'chave', NIVEL_AVISO,
                'Chave Pix repetida (ja aparece na linha {}). Pagamento '
                'duplicado?'.format(vistas[chave])))
        else:
            vistas[chave] = i

    alertas.sort(key=lambda x: (x.linha, ORDEM_NIVEL.get(x.nivel, 9)))
    return alertas


def nivel_da_linha(alertas, numero):
    """Pior nivel encontrado na linha (para colorir a tabela)."""
    niveis = [x.nivel for x in alertas if x.linha == numero]
    for n in (NIVEL_ANOMALIA, NIVEL_ERRO, NIVEL_AVISO):
        if n in niveis:
            return n
    return ''


def niveis_por_linha(alertas):
    """
    {numero_da_linha: pior_nivel} numa passada so.
    Usar isto em vez de chamar nivel_da_linha() dentro de um laco: com muitas
    linhas a busca repetida vira O(n^2) e a janela congela.
    """
    mapa = {}
    for a in alertas:
        atual = mapa.get(a.linha)
        if atual is None or ORDEM_NIVEL.get(a.nivel, 9) < ORDEM_NIVEL.get(atual, 9):
            mapa[a.linha] = a.nivel
    return mapa


def resumo(linhas):
    """(quantidade, soma dos valores como Decimal)."""
    total = Decimal('0')
    for linha in linhas:
        dec, _, _ = parse_valor(linha.get('valor'))
        if dec is not None:
            total += dec
    return len(linhas), total
