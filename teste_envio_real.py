# -*- coding: utf-8 -*-
"""
Teste manual: envia UM pagamento Pix real via API do Inter Empresas.

Isto e transferencia de dinheiro de verdade, ainda que de valor baixo - por
isso e um script separado, que nunca e chamado pelo app e so envia depois de
uma confirmacao digitada. Usa o mesmo caminho de codigo (inter_api.py) da
integracao definitiva, entao um sucesso aqui confirma que tudo esta pronto.

A chave de destino e perguntada na hora (ou lida da variavel de ambiente
PIX_TESTE_CHAVE); o tipo (telefone, e-mail, CPF/CNPJ ou aleatoria) e detectado
sozinho.

Rodar:
    python teste_envio_real.py
"""

import os
import sys

import inter_api as I
import validacoes as V

VALOR = '1,00'
DESCRICAO = 'Teste de integracao API Inter'


def main():
    try:
        cred = I.carregar_credenciais()
    except I.ErroInterAPI as e:
        print('ERRO ao carregar credenciais:', e)
        return 1

    print('Ambiente configurado: {}'.format(cred['ambiente']))

    chave = (os.environ.get('PIX_TESTE_CHAVE')
             or input('Chave Pix de destino (telefone, e-mail, CPF/CNPJ ou aleatoria): ')
             ).strip()
    tipo_chave = V.infere_tipo_chave(chave)
    if not tipo_chave:
        print('Nao consegui identificar o tipo da chave informada. Nada foi enviado.')
        return 1

    linha = {
        'nome': 'Teste de integracao',
        'tipo_chave': tipo_chave,
        'chave': chave,
        'tipo_doc': '',
        'documento': '',
        'valor': VALOR,
        'data': '',
        'seu_numero': '',
    }
    chave_formatada = I.valor_chave_pix(linha)

    print()
    print('Vou enviar R$ {} para a chave Pix "{}" ({}).'.format(
        VALOR, chave_formatada, cred['ambiente'].upper()))
    resposta = input('Digite CONFIRMAR para prosseguir (qualquer outra coisa cancela): ')
    if resposta.strip().upper() != 'CONFIRMAR':
        print('Cancelado - nada foi enviado.')
        return 0

    try:
        resposta = I.enviar_pagamento_pix(linha, cred, descricao=DESCRICAO)
        resultado = {'numero': 0, 'linha': linha, 'ok': True, 'resposta': resposta}
    except I.ErroInterAPI as e:
        I.registrar_log({'numero': 0, 'linha': linha, 'ok': False, 'erro': str(e)})
        print()
        print('ERRO ao enviar:', e)
        return 1

    I.registrar_log(resultado)
    print()
    print('Resposta do banco:')
    for campo, valor in resposta.items():
        print('  {}: {}'.format(campo, valor))

    codigo = resposta.get('codigoSolicitacao')
    if codigo:
        print()
        print('Consultando status (GET /pix/{codigoSolicitacao})...')
        try:
            status = I.consultar_pagamento_pix(codigo, cred)
            print(status)
        except I.ErroInterAPI as e:
            print('Nao foi possivel consultar agora:', e)

    return 0


if __name__ == '__main__':
    sys.exit(main())
