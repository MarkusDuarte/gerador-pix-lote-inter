# -*- coding: utf-8 -*-
"""
Leitura da planilha bruta (pandas) e escrita da planilha final (openpyxl)
no formato de importacao de Pix em lote do Banco Inter Empresas.
"""

import os
from datetime import date
from decimal import ROUND_HALF_UP, Decimal

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from validacoes import (
    CABECALHOS, CAMPOS, ROTULOS, TIPOS_CHAVE, TIPOS_DOC,
    Correcao, formata_data, formata_valor_texto, inferir_campos_faltantes,
    normalizar_linha, parse_data, parse_valor, sem_acento, texto,
)


class ErroPlanilha(Exception):
    """Falha tratada de leitura: sempre vira messagebox, nunca derruba o app."""


# --------------------------------------------------------------------------- #
# Leitura da planilha bruta
# --------------------------------------------------------------------------- #

def ler_arquivo_bruto(caminho):
    """
    Le .xlsx/.xlsm/.csv/.txt e devolve (colunas, registros).
    'registros' e uma lista de dicts {nome_da_coluna: valor_str}.
    Tudo como texto, para nao perder zero a esquerda.
    """
    try:
        import pandas as pd
    except ImportError:                                  # pragma: no cover
        raise ErroPlanilha('A biblioteca pandas nao esta instalada.\n'
                           'Rode: pip install pandas openpyxl')

    if not os.path.isfile(caminho):
        raise ErroPlanilha('Arquivo nao encontrado:\n{}'.format(caminho))

    ext = os.path.splitext(caminho)[1].lower()
    try:
        if ext in ('.csv', '.txt'):
            df = None
            ultimo = None
            for enc in ('utf-8-sig', 'latin-1'):
                try:
                    df = pd.read_csv(caminho, dtype=str, sep=None,
                                     engine='python', encoding=enc,
                                     keep_default_na=False)
                    break
                except UnicodeDecodeError as exc:
                    ultimo = exc
                    continue
            if df is None:
                raise ErroPlanilha(
                    'Nao consegui ler o CSV (codificacao). Detalhe: {}'
                    .format(ultimo))
        elif ext in ('.xlsx', '.xlsm', '.xls'):
            df = pd.read_excel(caminho, dtype=str, keep_default_na=False)
        else:
            raise ErroPlanilha(
                'Extensao "{}" nao suportada. Use .xlsx, .xls ou .csv.'
                .format(ext or '(sem extensao)'))
    except ErroPlanilha:
        raise
    except Exception as exc:
        raise ErroPlanilha('Nao consegui abrir o arquivo:\n{}'.format(exc))

    if df is None or df.empty:
        raise ErroPlanilha('A planilha nao tem nenhuma linha de dados.')

    colunas = [texto(c) if texto(c) else 'Coluna {}'.format(i + 1)
               for i, c in enumerate(df.columns)]

    registros = []
    for _, serie in df.iterrows():
        reg = {}
        for col_original, col_nome in zip(df.columns, colunas):
            reg[col_nome] = texto(serie[col_original])
        if any(v for v in reg.values()):
            registros.append(reg)

    if not registros:
        raise ErroPlanilha('A planilha so tem linhas em branco.')

    return colunas, registros


# Palavras-chave para adivinhar de qual coluna vem cada campo
_PISTAS = {
    'nome': ['nome do favorecido', 'favorecido', 'nome', 'razao social',
             'razao', 'beneficiario', 'cliente', 'fornecedor'],
    'tipo_chave': ['tipo de chave', 'tipo chave', 'tipochave', 'tipo da chave',
                   'tipo pix'],
    'chave': ['chave pix', 'chave', 'pix'],
    'tipo_doc': ['tipo doc', 'tipo de doc', 'tipo documento', 'tipo pessoa',
                 'pessoa', 'tipo'],
    'documento': ['cpf/cnpj', 'cpf cnpj', 'cpfcnpj', 'cnpj/cpf', 'documento',
                  'doc', 'cpf', 'cnpj'],
    'valor': ['valor (r$)', 'valor r$', 'valor', 'vlr', 'total', 'pagamento'],
    'data': ['data pagamento', 'data de pagamento', 'data pgto', 'vencimento',
             'data'],
    'seu_numero': ['seu numero', 'seu num', 'identificador', 'referencia',
                   'ref', 'nosso numero', 'id'],
}


def _chave_comparacao(s):
    return sem_acento(s).lower().strip()


def sugerir_mapeamento(colunas):
    """
    Adivinha qual coluna da origem alimenta cada campo de saida.
    Retorna {campo: coluna_ou_''}. Casamento exato do cabecalho oficial vence.
    """
    normalizadas = {c: _chave_comparacao(c) for c in colunas}
    oficiais = {_chave_comparacao(h): CAMPOS[i]
                for i, h in enumerate(CABECALHOS)}

    mapa = {c: '' for c in CAMPOS}
    usadas = set()

    # 1) cabecalho identico ao formato oficial
    for coluna, norm in normalizadas.items():
        campo = oficiais.get(norm)
        if campo and not mapa[campo]:
            mapa[campo] = coluna
            usadas.add(coluna)

    # 2) pistas por palavra-chave (da mais especifica para a mais generica)
    for campo in CAMPOS:
        if mapa[campo]:
            continue
        for pista in _PISTAS[campo]:
            achou = None
            for coluna, norm in normalizadas.items():
                if coluna in usadas:
                    continue
                if norm == pista:
                    achou = coluna
                    break
            if achou is None:
                for coluna, norm in normalizadas.items():
                    if coluna in usadas:
                        continue
                    if pista in norm:
                        achou = coluna
                        break
            if achou:
                mapa[campo] = achou
                usadas.add(achou)
                break

    return mapa


def aplicar_mapeamento(registros, mapa, data_padrao='', inferir=True):
    """
    Converte registros brutos em linhas do formato de saida.
    Retorna (linhas, correcoes). Colunas ausentes viram campo vazio (o painel
    de revisao acusa depois) - nunca levanta excecao por coluna faltando.
    """
    linhas = []
    correcoes = []

    for i, reg in enumerate(registros, start=1):
        linha = {}
        for campo in CAMPOS:
            coluna = mapa.get(campo) or ''
            linha[campo] = texto(reg.get(coluna, '')) if coluna else ''

        if not texto(linha['data']) and data_padrao:
            linha['data'] = data_padrao
            correcoes.append(Correcao(i, ROTULOS['data'], '(vazio)',
                                      data_padrao, 'data padrao da importacao'))

        # normaliza primeiro: a deducao trabalha sobre os digitos ja limpos e
        # tambem cobre o campo que a normalizacao zerou por vir invalido da
        # origem (coluna mapeada errada, por exemplo).
        linha, cs = normalizar_linha(linha, i)
        correcoes.extend(cs)

        if inferir:
            linha, cs = inferir_campos_faltantes(linha, i)
            correcoes.extend(cs)

        linhas.append(linha)

    return linhas, correcoes


def colunas_faltantes(mapa):
    """Campos obrigatorios sem coluna de origem definida."""
    return [ROTULOS[c] for c in CAMPOS
            if c != 'seu_numero' and not mapa.get(c)]


# --------------------------------------------------------------------------- #
# Escrita da planilha final
# --------------------------------------------------------------------------- #

AZUL = '1F4E79'
AZUL_CLARO = 'D6E4F0'
BRANCO = 'FFFFFF'

LARGURAS = [34, 18, 40, 20, 30, 14, 26, 20]


def nome_arquivo_padrao(hoje=None):
    hoje = hoje or date.today()
    return 'PAGAMENTOS_INTER_CONSOLIDADO_{}.xlsx'.format(
        hoje.strftime('%d-%m-%Y'))


def _valor_celula(bruto, como_texto):
    dec, _, _ = parse_valor(bruto)
    if dec is None:
        return texto(bruto), '@'
    if como_texto:
        return formata_valor_texto(dec), '@'
    return float(dec.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)), '#,##0.00'


def escrever_planilha(caminho, linhas, valor_como_texto=False,
                      correcoes=None, incluir_aba_correcoes=True,
                      alertas_ignorados=0):
    """
    Gera o .xlsx no formato de importacao do Inter.

    - aba unica obrigatoria "Pagamentos" com os 8 cabecalhos exatos;
    - CPF/CNPJ, data e "seu numero" gravados como TEXTO (number_format '@'),
      preservando zero a esquerda;
    - aba opcional "Correcoes" com o que foi normalizado automaticamente.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = 'Pagamentos'

    for col, titulo in enumerate(CABECALHOS, start=1):
        c = ws.cell(row=1, column=col, value=titulo)
        c.font = Font(name='Calibri', bold=True, size=11, color=BRANCO)
        c.fill = PatternFill('solid', fgColor=AZUL)
        c.alignment = Alignment(horizontal='center', vertical='center',
                                wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = LARGURAS[col - 1]
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = 'A2'

    for i, linha in enumerate(linhas, start=2):
        ws.cell(row=i, column=1, value=texto(linha.get('nome')))

        ws.cell(row=i, column=2, value=texto(linha.get('tipo_chave')))
        ws.cell(row=i, column=3, value=texto(linha.get('chave')))
        c = ws.cell(row=i, column=3)
        c.number_format = '@'

        ws.cell(row=i, column=4, value=texto(linha.get('tipo_doc')))

        # CPF/CNPJ: texto puro, so digitos, zero a esquerda preservado
        doc = ''.join(ch for ch in texto(linha.get('documento')) if ch.isdigit())
        c = ws.cell(row=i, column=5, value=doc)
        c.number_format = '@'
        c.alignment = Alignment(horizontal='left')

        valor, fmt = _valor_celula(linha.get('valor'), valor_como_texto)
        c = ws.cell(row=i, column=6, value=valor)
        c.number_format = fmt

        d = parse_data(linha.get('data'))
        c = ws.cell(row=i, column=7,
                    value=formata_data(d) if d else texto(linha.get('data')))
        c.number_format = '@'

        sn = texto(linha.get('seu_numero')).replace(';', '').replace(' ', '')
        c = ws.cell(row=i, column=8, value=sn)
        c.number_format = '@'

    # listas suspensas para quem abrir e editar a planilha antes de importar
    ultima = max(len(linhas) + 1, 2)
    dv_chave = DataValidation(type='list',
                              formula1='"{}"'.format(','.join(TIPOS_CHAVE)),
                              allow_blank=True)
    dv_chave.sqref = 'B2:B{}'.format(ultima)
    ws.add_data_validation(dv_chave)

    dv_doc = DataValidation(type='list',
                            formula1='"{}"'.format(','.join(TIPOS_DOC)),
                            allow_blank=True)
    dv_doc.sqref = 'D2:D{}'.format(ultima)
    ws.add_data_validation(dv_doc)

    if incluir_aba_correcoes:
        _aba_correcoes(wb, correcoes or [], len(linhas), alertas_ignorados)

    try:
        wb.save(caminho)
    except PermissionError:
        raise ErroPlanilha(
            'Nao consegui salvar em:\n{}\n\nO arquivo pode estar aberto no '
            'Excel. Feche-o e tente de novo.'.format(caminho))
    except Exception as exc:
        raise ErroPlanilha('Falha ao salvar a planilha:\n{}'.format(exc))

    return caminho


def _aba_correcoes(wb, correcoes, total_linhas, alertas_ignorados):
    ws = wb.create_sheet('Correcoes')
    ws.sheet_view.showGridLines = False

    ws['A1'] = 'Registro de normalizacoes automaticas'
    ws['A1'].font = Font(name='Calibri', bold=True, size=13, color=AZUL)
    ws.row_dimensions[1].height = 24

    ws['A2'] = 'Gerado em {} - {} linha(s) - {} alerta(s) ignorado(s)'.format(
        date.today().strftime('%d/%m/%Y'), total_linhas, alertas_ignorados)
    ws['A2'].font = Font(name='Calibri', size=10, italic=True, color='595959')

    cabecalhos = ['Linha', 'Campo', 'Valor original', 'Valor gravado', 'Motivo']
    for col, titulo in enumerate(cabecalhos, start=1):
        c = ws.cell(row=4, column=col, value=titulo)
        c.font = Font(name='Calibri', bold=True, size=10, color=AZUL)
        c.fill = PatternFill('solid', fgColor=AZUL_CLARO)
    for col, larg in enumerate([8, 24, 30, 30, 60], start=1):
        ws.column_dimensions[get_column_letter(col)].width = larg

    linha_atual = 5
    for c in correcoes:
        ws.cell(row=linha_atual, column=1, value=c.linha)
        ws.cell(row=linha_atual, column=2, value=c.campo)
        ws.cell(row=linha_atual, column=3, value=c.de or '(vazio)')
        ws.cell(row=linha_atual, column=4, value=c.para or '(vazio)')
        ws.cell(row=linha_atual, column=5, value=c.motivo)
        for col in range(1, 6):
            ws.cell(row=linha_atual, column=col).font = Font(
                name='Calibri', size=10)
            ws.cell(row=linha_atual, column=col).number_format = '@'
        linha_atual += 1

    if not correcoes:
        ws.cell(row=5, column=1,
                value='Nenhuma correcao automatica foi necessaria.')
        ws.cell(row=5, column=1).font = Font(name='Calibri', size=10,
                                             italic=True)


def escrever_modelo_vazio(caminho):
    """Planilha modelo, so com os cabecalhos, para preencher a mao."""
    return escrever_planilha(caminho, [], incluir_aba_correcoes=False)
