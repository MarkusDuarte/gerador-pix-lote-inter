# -*- coding: utf-8 -*-
"""
Cliente da API do Inter Empresas (Banking) para enviar pagamentos Pix
diretamente, no lugar de gerar e subir um arquivo de remessa CNAB 240.

Autenticacao: OAuth2 client_credentials + TLS mutuo (certificado/chave
baixados no Internet Banking > Solucoes para sua empresa > Nova Integracao).
O certificado e a chave sao enviados em TODA chamada, inclusive a de token.

Ambientes:
  producao: https://cdpj.partners.bancointer.com.br
  sandbox:  https://cdpj-sandbox.partners.uatinter.co
            (dados/pagamentos ficticios - nao move dinheiro de verdade;
            use para testar a integracao antes de ligar para producao)

Referencia: https://developers.inter.co/references/banking (secoes "Token"
e "Pix Pagamento").

As credenciais (client_id, client_secret, caminho do certificado/chave) NAO
ficam dentro deste projeto: moram em %APPDATA%/GeradorPixInter/inter_api/,
fora da pasta que build_exe.bat empacota, para nunca serem copiadas junto
com o .exe nem com uma copia da pasta do app.
"""

import json
import os
import sys
import time
import uuid
from datetime import datetime
from decimal import Decimal

import requests

import validacoes as V

BASE_URLS = {
    'producao': 'https://cdpj.partners.bancointer.com.br',
    'sandbox': 'https://cdpj-sandbox.partners.uatinter.co',
}

SCOPE_PAGAMENTO_ENVIAR = 'pagamento-pix.write'
SCOPE_PAGAMENTO_CONSULTAR = 'pagamento-pix.read'
SCOPE_EXTRATO = 'extrato.read'

RATE_LIMIT_INTERVALO_SEGUNDOS = 1.1  # API permite 1 chamada/segundo


class ErroInterAPI(Exception):
    """Erro tratado de comunicacao com a API do Inter (nunca um traceback cru)."""


# --------------------------------------------------------------------------- #
# Credenciais
# --------------------------------------------------------------------------- #

def pasta_credenciais():
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.path.join(base, 'GeradorPixInter', 'inter_api')


def carregar_credenciais():
    """
    Le client_id/client_secret/ambiente de credenciais.json e resolve os
    caminhos do certificado/chave, todos dentro de pasta_credenciais().
    """
    pasta = pasta_credenciais()
    caminho = os.path.join(pasta, 'credenciais.json')
    if not os.path.isfile(caminho):
        raise ErroInterAPI(
            'Credenciais da API do Inter nao encontradas em:\n{}\n\n'
            'Gere a integracao no Internet Banking (Solucoes para sua '
            'empresa > Nova Integracao), baixe o certificado/chave e salve '
            'tudo nessa pasta (client_id e client_secret em '
            'credenciais.json).'.format(caminho))

    # utf-8-sig: aceita tanto UTF-8 puro quanto com BOM (o PowerShell 5.1
    # grava BOM por padrao com "Set-Content -Encoding utf8").
    with open(caminho, 'r', encoding='utf-8-sig') as f:
        cred = json.load(f)

    for campo in ('client_id', 'client_secret'):
        if not cred.get(campo):
            raise ErroInterAPI(
                '"{}" nao configurado em {}'.format(campo, caminho))

    cred['_cert_path'] = os.path.join(pasta, cred.get('certificado') or 'certificado.crt')
    cred['_key_path'] = os.path.join(pasta, cred.get('chave') or 'chave.key')
    for rotulo, campo in (('certificado', '_cert_path'), ('chave', '_key_path')):
        if not os.path.isfile(cred[campo]):
            raise ErroInterAPI(
                'Arquivo de {} nao encontrado:\n{}'.format(rotulo, cred[campo]))

    cred.setdefault('ambiente', 'producao')
    if cred['ambiente'] not in BASE_URLS:
        raise ErroInterAPI('Ambiente "{}" invalido (use producao ou sandbox).'
                           .format(cred['ambiente']))
    return cred


# --------------------------------------------------------------------------- #
# Autenticacao (token OAuth2, com cache em memoria - valido por 60 minutos)
# --------------------------------------------------------------------------- #

_cache_token = {}


def _mensagem_erro(resp):
    """Extrai a mensagem mais util possivel do corpo de erro do Inter."""
    try:
        corpo = resp.json()
    except ValueError:
        return '{} {}: {}'.format(resp.status_code, resp.reason, resp.text[:300])

    partes = []
    for campo in ('title', 'detail'):
        if corpo.get(campo):
            partes.append(str(corpo[campo]))
    for v in corpo.get('violacoes') or []:
        desc = v.get('razao') or v.get('propriedade') or str(v)
        partes.append(str(desc))
    if corpo.get('erros'):
        partes.append('; '.join(str(e) for e in corpo['erros']))
    if not partes:
        partes.append(json.dumps(corpo, ensure_ascii=False)[:300])
    return '{} {}: {}'.format(resp.status_code, resp.reason, ' | '.join(partes))


def obter_token(cred, escopo):
    ambiente = cred['ambiente']
    agora = time.time()
    chave_cache = (ambiente, cred['client_id'], escopo)
    em_cache = _cache_token.get(chave_cache)
    if em_cache and em_cache['expira_em'] > agora + 30:
        return em_cache['access_token']

    url = BASE_URLS[ambiente] + '/oauth/v2/token'
    dados = {
        'client_id': cred['client_id'],
        'client_secret': cred['client_secret'],
        'grant_type': 'client_credentials',
        'scope': escopo,
    }
    try:
        resp = requests.post(
            url, data=dados, cert=(cred['_cert_path'], cred['_key_path']),
            timeout=30)
    except requests.exceptions.SSLError as exc:
        raise ErroInterAPI(
            'Falha no certificado/chave ao autenticar ({}): {}'.format(
                ambiente, exc))
    except requests.exceptions.RequestException as exc:
        raise ErroInterAPI('Falha de rede ao autenticar ({}): {}'.format(
            ambiente, exc))

    if resp.status_code != 200:
        raise ErroInterAPI('Falha ao obter token ({}): {}'.format(
            ambiente, _mensagem_erro(resp)))

    corpo = resp.json()
    _cache_token[chave_cache] = {
        'access_token': corpo['access_token'],
        'expira_em': agora + corpo.get('expires_in', 3600),
    }
    return corpo['access_token']


# --------------------------------------------------------------------------- #
# Pix Pagamento
# --------------------------------------------------------------------------- #

def valor_chave_pix(linha):
    """
    Deduz o VALOR da chave Pix a enviar para a API a partir de uma linha no
    formato de validacoes.CAMPOS. A API do Inter nao distingue o tipo da
    chave por um campo separado (ao contrario do CNAB 240) - so quer o
    texto da chave em si.
    """
    tipo = V.texto(linha.get('tipo_chave'))
    chave = V.texto(linha.get('chave'))
    if tipo == 'telefone':
        d = V.digitos_telefone(chave)
        return '+55' + d if d else ''
    if tipo == 'cpf_cnpj':
        return V.so_digitos(chave) or V.so_digitos(linha.get('documento'))
    return chave  # email, aleatoria


def montar_payload_pix(linha, descricao=''):
    dec, _, _ = V.parse_valor(linha.get('valor'))
    if dec is None:
        raise ErroInterAPI('Valor invalido: {!r}'.format(linha.get('valor')))
    data_pgto = V.parse_data(linha.get('data'))
    chave = valor_chave_pix(linha)
    if not chave:
        raise ErroInterAPI('Nao foi possivel montar a chave Pix para {!r}'
                           .format(linha.get('nome')))

    desc = (descricao or V.texto(linha.get('seu_numero')) or
            V.texto(linha.get('nome')))[:140]

    corpo = {
        'valor': float(dec.quantize(Decimal('0.01'))),
        'descricao': desc,
        'destinatario': {'tipo': 'CHAVE', 'chave': chave},
    }
    if data_pgto:
        corpo['dataPagamento'] = data_pgto.strftime('%Y-%m-%d')
    return corpo


def enviar_pagamento_pix(linha, cred, descricao='', id_idempotente=None):
    """
    Envia UM pagamento Pix (POST /pix). linha: dict no formato de
    validacoes.CAMPOS, ja validada (sem NIVEL_ERRO).

    Retorna o corpo da resposta (dict) em caso de sucesso - normalmente
    contem codigoSolicitacao e tipoRetorno ("EFETIVADO" ou "APROVACAO", este
    ultimo quando a conta exige aprovacao manual no Internet Banking antes
    da execucao).

    Levanta ErroInterAPI com a mensagem estruturada do banco em caso de erro
    (nunca um traceback cru).
    """
    token = obter_token(cred, SCOPE_PAGAMENTO_ENVIAR)
    payload = montar_payload_pix(linha, descricao)

    headers = {
        'Authorization': 'Bearer ' + token,
        'x-id-idempotente': id_idempotente or str(uuid.uuid4()),
    }
    if cred.get('conta_corrente'):
        headers['x-conta-corrente'] = str(cred['conta_corrente'])

    url = BASE_URLS[cred['ambiente']] + '/banking/v2/pix'
    try:
        resp = requests.post(url, json=payload, headers=headers,
                             cert=(cred['_cert_path'], cred['_key_path']),
                             timeout=30)
    except requests.exceptions.RequestException as exc:
        raise ErroInterAPI('Falha de rede ao enviar Pix: {}'.format(exc))

    if resp.status_code >= 400:
        raise ErroInterAPI(_mensagem_erro(resp))
    return resp.json()


def consultar_pagamento_pix(codigo_solicitacao, cred):
    """GET /pix/{codigoSolicitacao} - status e eventuais erros da transacao."""
    token = obter_token(cred, SCOPE_PAGAMENTO_CONSULTAR)
    url = '{}/banking/v2/pix/{}'.format(BASE_URLS[cred['ambiente']],
                                        codigo_solicitacao)
    try:
        resp = requests.get(url, headers={'Authorization': 'Bearer ' + token},
                            cert=(cred['_cert_path'], cred['_key_path']),
                            timeout=30)
    except requests.exceptions.RequestException as exc:
        raise ErroInterAPI('Falha de rede ao consultar Pix: {}'.format(exc))
    if resp.status_code >= 400:
        raise ErroInterAPI(_mensagem_erro(resp))
    return resp.json()


def consultar_saldo(cred):
    """
    GET /saldo - so leitura, nao move dinheiro. Util como teste de conexao:
    confirma que certificado + client_id/secret realmente autenticam antes
    de tentar qualquer coisa que mexa em dinheiro.
    """
    token = obter_token(cred, SCOPE_EXTRATO)
    url = BASE_URLS[cred['ambiente']] + '/banking/v2/saldo'
    try:
        resp = requests.get(url, headers={'Authorization': 'Bearer ' + token},
                            cert=(cred['_cert_path'], cred['_key_path']),
                            timeout=30)
    except requests.exceptions.RequestException as exc:
        raise ErroInterAPI('Falha de rede ao consultar saldo: {}'.format(exc))
    if resp.status_code >= 400:
        raise ErroInterAPI(_mensagem_erro(resp))
    return resp.json()


# --------------------------------------------------------------------------- #
# Classificacao de erro e log persistente de envios
# --------------------------------------------------------------------------- #

# Fragmentos de mensagem que o Inter (ou o retorno do DICT) usa para dizer
# que a chave Pix em si nao existe/nao esta ativa - nao e um problema de
# formato nem de saldo, e do favorecido ainda nao ter cadastrado aquela
# chave no banco dele. Ver tambem a Nota 01 do manual CNAB 240 ("PN" =
# "Chave nao cadastrada no DICT", "PK" = "Chave de pagamento invalida").
_PADROES_CHAVE_NAO_CADASTRADA = (
    'não cadastrada', 'nao cadastrada', 'encontrada', 'localizada',
    'not found', 'inexistente', 'chave invalida', 'chave inválida', 'dict',
)


def classificar_erro(mensagem):
    """
    'CHAVE_NAO_CADASTRADA' quando a mensagem de erro bate com um dos
    padroes conhecidos de chave Pix inexistente/nao cadastrada; senao
    'ERRO_GENERICO' (valor invalido, saldo insuficiente, etc.).
    """
    m = (mensagem or '').lower()
    for padrao in _PADROES_CHAVE_NAO_CADASTRADA:
        if padrao in m:
            return 'CHAVE_NAO_CADASTRADA'
    return 'ERRO_GENERICO'


def caminho_log():
    """Historico de envios, ao lado do .py/.exe - sem dado sensivel (nunca
    grava client_secret nem certificado, so nome/chave/valor/resultado)."""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, 'log_envios_pix.jsonl')


def registrar_log(resultado):
    """Acrescenta uma linha (JSON Lines) ao historico com o resultado de UM envio."""
    linha = resultado['linha']
    if resultado['ok']:
        status = resultado['resposta'].get('tipoRetorno', 'OK')
        detalhe = resultado['resposta'].get('codigoSolicitacao', '')
        categoria = 'OK'
    else:
        detalhe = resultado['erro']
        status = 'ERRO'
        categoria = classificar_erro(detalhe)

    registro = {
        'quando': datetime.now().isoformat(timespec='seconds'),
        'numero': resultado.get('numero'),
        'nome': linha.get('nome', ''),
        'tipo_chave': linha.get('tipo_chave', ''),
        'chave': valor_chave_pix(linha),
        'valor': linha.get('valor', ''),
        'status': status,
        'categoria': categoria,
        'detalhe': detalhe,
    }
    try:
        with open(caminho_log(), 'a', encoding='utf-8') as f:
            f.write(json.dumps(registro, ensure_ascii=False) + '\n')
    except OSError:
        pass  # log e conveniencia - nunca deve derrubar o envio em si
    return registro


def ler_log(limite=500):
    """Ultimos `limite` registros do historico, na ordem em que foram gravados."""
    caminho = caminho_log()
    if not os.path.isfile(caminho):
        return []
    registros = []
    with open(caminho, 'r', encoding='utf-8') as f:
        for linha_bruta in f:
            linha_bruta = linha_bruta.strip()
            if not linha_bruta:
                continue
            try:
                registros.append(json.loads(linha_bruta))
            except ValueError:
                continue
    return registros[-limite:]


def enviar_lote(pagamentos, cred, descricao='', progresso=None):
    """
    Envia varios pagamentos, um POST /pix por vez, respeitando o limite de
    1 chamada/segundo. NAO para no primeiro erro - cada linha que falhar
    fica registrada no resultado (e no historico persistente), para revisao
    manual depois.

    pagamentos: lista de (numero_da_linha, linha) - mesmo formato que
                cnab240_pix.separar_validas devolve em 'validas'.
    progresso: callback opcional (indice, total, resultado_desta_linha)
               chamado apos cada envio.

    Retorna lista de dicts: {numero, linha, ok, resposta|erro}.
    """
    resultados = []
    total = len(pagamentos)
    for i, (numero, linha) in enumerate(pagamentos, start=1):
        try:
            resposta = enviar_pagamento_pix(linha, cred, descricao)
            resultado = {'numero': numero, 'linha': linha, 'ok': True,
                        'resposta': resposta}
        except ErroInterAPI as exc:
            resultado = {'numero': numero, 'linha': linha, 'ok': False,
                        'erro': str(exc)}
        resultados.append(resultado)
        registrar_log(resultado)
        if progresso:
            progresso(i, total, resultado)
        if i < total:
            time.sleep(RATE_LIMIT_INTERVALO_SEGUNDOS)
    return resultados


def exportar_resultados(caminho, resultados):
    """
    Grava um CSV (Linha, Nome, Status, Codigo solicitacao / Erro) com o
    resultado de cada envio - registro de auditoria de uma rodada de envios.
    """
    import csv
    with open(caminho, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f, delimiter=';')
        w.writerow(['Linha', 'Nome', 'Chave Pix', 'Valor', 'Status',
                   'Codigo solicitacao / Erro'])
        for r in resultados:
            linha = r['linha']
            if r['ok']:
                status = r['resposta'].get('tipoRetorno', 'OK')
                detalhe = r['resposta'].get('codigoSolicitacao', '')
            else:
                status = 'ERRO'
                detalhe = r['erro']
            w.writerow([r['numero'], linha.get('nome', ''),
                       valor_chave_pix(linha), linha.get('valor', ''),
                       status, detalhe])
    return caminho
