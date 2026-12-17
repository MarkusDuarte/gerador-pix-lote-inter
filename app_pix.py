# -*- coding: utf-8 -*-
"""
Gerador de planilha de Pix em lote - Banco Inter Empresas.

Aplicativo desktop (Tkinter) que consolida favorecidos digitados a mao e/ou
importados de uma planilha bruta, mostra um painel de revisao com todos os
problemas encontrados e gera o .xlsx no formato de importacao do Inter.

Rodar:      python app_pix.py
Empacotar:  build_exe.bat  (PyInstaller --onefile --windowed)
"""

import os
import queue
import sys
import threading
import traceback
from datetime import date

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import cnab240_pix as C240
import inter_api as IAPI
import validacoes as V
from planilha import (
    ErroPlanilha, aplicar_mapeamento, colunas_faltantes, escrever_planilha,
    ler_arquivo_bruto, nome_arquivo_padrao, sugerir_mapeamento,
)

APP_TITULO = 'Gerador de Pix em lote - Banco Inter'

COR_FUNDO = '#f4f6f8'
COR_TITULO = '#1f4e79'
COR_ERRO_BG = '#ffd9d9'
COR_ANOMALIA_BG = '#fff3b0'
COR_AVISO_BG = '#e3eefc'
COR_OK_BG = '#ffffff'

COR_ERRO_FG = '#b02a2a'
COR_ANOMALIA_FG = '#8a6100'
COR_AVISO_FG = '#2f5597'
COR_OK_FG = '#1e8449'

TEXTO_NIVEL = {
    V.NIVEL_ERRO: 'ERRO',
    V.NIVEL_ANOMALIA: 'ANOMALIA',
    V.NIVEL_AVISO: 'aviso',
}


def caminho_log():
    """Log ao lado do .exe/.py; se a pasta for somente leitura, cai no TEMP."""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    caminho = os.path.join(base, 'pix_lote_erros.log')
    try:
        with open(caminho, 'a', encoding='utf-8'):
            pass
        return caminho
    except Exception:
        import tempfile
        return os.path.join(tempfile.gettempdir(), 'pix_lote_erros.log')


def log_evento(msg):
    """
    Trilha de execucao, gravada e liberada em disco IMEDIATAMENTE.

    Existe para o caso em que o processo morre sem traceback (crash nativo do
    dialogo de arquivo do Windows, DLL do pandas/numpy abortando, etc.):
    a ultima linha do log diz exatamente onde parou.
    """
    from datetime import datetime
    try:
        with open(caminho_log(), 'a', encoding='utf-8') as f:
            f.write('{} | {}\n'.format(
                datetime.now().strftime('%H:%M:%S'), msg))
            f.flush()
            os.fsync(f.fileno())
    except Exception:
        pass


def registrar_erro(contexto, exc_info=None):
    """Grava o traceback completo no log e devolve (caminho, texto)."""
    from datetime import datetime
    texto = ''.join(traceback.format_exception(*(exc_info or sys.exc_info())))
    caminho = caminho_log()
    try:
        with open(caminho, 'a', encoding='utf-8') as f:
            f.write('\n{}\n{} - {}\n{}\n'.format(
                '=' * 70, datetime.now().strftime('%d/%m/%Y %H:%M:%S'),
                contexto, texto))
    except Exception:
        pass
    return caminho, texto


def ativar_dpi():
    """
    Evita janela borrada em telas com escala do Windows.

    Usa SetProcessDPIAware() (system-DPI-aware) de proposito, e NAO
    SetProcessDpiAwareness(1) (per-monitor): o modo per-monitor tem historico
    de derrubar o dialogo comum de arquivo do Windows sem deixar traceback.
    Defina PIX_SEM_DPI=1 para desligar de vez.
    """
    if os.environ.get('PIX_SEM_DPI'):
        log_evento('DPI desligado por PIX_SEM_DPI')
        return
    try:
        import ctypes
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


# --------------------------------------------------------------------------- #
# Dialogo: adicionar / editar favorecido (Modo A)
# --------------------------------------------------------------------------- #

class DialogoFavorecido(tk.Toplevel):
    """Formulario de um favorecido, com validacao em tempo real por campo."""

    def __init__(self, pai, linha=None, titulo='Adicionar favorecido'):
        tk.Toplevel.__init__(self, pai)
        self.title(titulo)
        self.resizable(False, False)
        self.transient(pai)
        self.resultado = None
        self.adicionar_outro = False
        self._modo_edicao = linha is not None
        self._tocado = set()

        base = linha or V.linha_vazia()
        if not self._modo_edicao and not base.get('data'):
            base['data'] = date.today().strftime('%d/%m/%Y')

        self.vars = {}
        self.dicas = {}

        quadro = ttk.Frame(self, padding=16)
        quadro.pack(fill='both', expand=True)

        ttk.Label(quadro, text=titulo,
                  font=('Segoe UI', 13, 'bold'),
                  foreground=COR_TITULO).grid(row=0, column=0, columnspan=3,
                                              sticky='w', pady=(0, 12))

        linha_grid = 1
        for campo in V.CAMPOS:
            rotulo = V.ROTULOS[campo]
            if campo in V.CAMPOS_OBRIGATORIOS:
                rotulo += ' *'
            ttk.Label(quadro, text=rotulo, font=('Segoe UI', 9)).grid(
                row=linha_grid, column=0, sticky='w', pady=(6, 0))

            var = tk.StringVar(value=V.texto(base.get(campo, '')))
            self.vars[campo] = var

            if campo == 'tipo_chave':
                w = ttk.Combobox(quadro, textvariable=var, width=38,
                                 state='readonly',
                                 values=list(V.TIPOS_CHAVE))
            elif campo == 'tipo_doc':
                w = ttk.Combobox(quadro, textvariable=var, width=38,
                                 state='readonly',
                                 values=list(V.TIPOS_DOC))
            else:
                w = ttk.Entry(quadro, textvariable=var, width=40,
                              font=('Segoe UI', 10))
            w.grid(row=linha_grid, column=1, sticky='we', pady=(6, 0))

            if campo == 'chave':
                ttk.Button(quadro, text='= documento', width=12,
                           command=self._copiar_documento).grid(
                    row=linha_grid, column=2, padx=(6, 0), pady=(6, 0))
            elif campo == 'data':
                ttk.Button(quadro, text='hoje', width=12,
                           command=self._data_hoje).grid(
                    row=linha_grid, column=2, padx=(6, 0), pady=(6, 0))

            linha_grid += 1
            dica = ttk.Label(quadro, text='', font=('Segoe UI', 8),
                             wraplength=430, justify='left')
            dica.grid(row=linha_grid, column=1, columnspan=2, sticky='w')
            self.dicas[campo] = dica
            linha_grid += 1

            var.trace_add('write', lambda *_a, c=campo: self._ao_digitar(c))

        quadro.columnconfigure(1, weight=1)

        self.resumo_dialogo = ttk.Label(
            quadro, text='', font=('Segoe UI', 9, 'bold'), wraplength=520,
            justify='left')
        self.resumo_dialogo.grid(row=linha_grid, column=0, columnspan=3,
                                 sticky='w', pady=(14, 0))
        linha_grid += 1

        botoes = ttk.Frame(quadro)
        botoes.grid(row=linha_grid, column=0, columnspan=3, sticky='e',
                    pady=(14, 0))
        ttk.Button(botoes, text='Cancelar',
                   command=self._cancelar).pack(side='right', padx=(6, 0))
        ttk.Button(botoes, text='Salvar',
                   command=self._salvar).pack(side='right')
        if not self._modo_edicao:
            ttk.Button(botoes, text='Salvar e adicionar outro',
                       command=self._salvar_e_continuar).pack(side='right',
                                                              padx=(0, 6))

        self.bind('<Escape>', lambda e: self._cancelar())
        self.bind('<Return>', lambda e: self._salvar())

        if self._modo_edicao:
            self._tocado.update(V.CAMPOS)
        self._revalidar()

        self.grab_set()
        self.update_idletasks()
        px = pai.winfo_rootx() + max((pai.winfo_width() - self.winfo_width()) // 2, 0)
        py = pai.winfo_rooty() + 40
        self.geometry('+{}+{}'.format(px, py))

    # -- acoes auxiliares ---------------------------------------------------- #

    def _copiar_documento(self):
        self.vars['chave'].set(V.so_digitos(self.vars['documento'].get()))
        if not self.vars['tipo_chave'].get():
            self.vars['tipo_chave'].set('cpf_cnpj')

    def _data_hoje(self):
        self.vars['data'].set(date.today().strftime('%d/%m/%Y'))

    def _ao_digitar(self, campo):
        self._tocado.add(campo)
        self._revalidar()

    def _linha_atual(self):
        return {c: self.vars[c].get() for c in V.CAMPOS}

    def _revalidar(self):
        linha = self._linha_atual()
        alertas = V.validar_linha(linha, 0)
        por_campo = {}
        for a in alertas:
            por_campo.setdefault(a.campo, []).append(a)

        piores = {V.NIVEL_ERRO: 0, V.NIVEL_ANOMALIA: 0, V.NIVEL_AVISO: 0}

        for campo in V.CAMPOS:
            lista = por_campo.get(campo, [])
            valor = V.texto(linha.get(campo))
            if not valor and campo not in self._tocado:
                lista = [a for a in lista if 'obrigatorio' not in a.mensagem]

            if not lista:
                if valor:
                    self.dicas[campo].configure(text='ok', foreground=COR_OK_FG)
                else:
                    obrig = campo in V.CAMPOS_OBRIGATORIOS
                    self.dicas[campo].configure(
                        text='obrigatorio' if obrig else 'opcional',
                        foreground='#8a8a8a')
                continue

            pior = min(lista, key=lambda a: V.ORDEM_NIVEL.get(a.nivel, 9))
            cor = {V.NIVEL_ERRO: COR_ERRO_FG,
                   V.NIVEL_ANOMALIA: COR_ANOMALIA_FG,
                   V.NIVEL_AVISO: COR_AVISO_FG}[pior.nivel]
            self.dicas[campo].configure(
                text=' | '.join(a.mensagem for a in lista), foreground=cor)
            for a in lista:
                piores[a.nivel] = piores.get(a.nivel, 0) + 1

        if piores[V.NIVEL_ERRO] or piores[V.NIVEL_ANOMALIA]:
            self.resumo_dialogo.configure(
                text='{} erro(s), {} anomalia(s). Voce pode salvar mesmo '
                     'assim - a revisao final continua mostrando.'.format(
                         piores[V.NIVEL_ERRO], piores[V.NIVEL_ANOMALIA]),
                foreground=COR_ERRO_FG)
        elif piores[V.NIVEL_AVISO]:
            self.resumo_dialogo.configure(
                text='{} aviso(s).'.format(piores[V.NIVEL_AVISO]),
                foreground=COR_AVISO_FG)
        else:
            self.resumo_dialogo.configure(text='Linha sem problemas.',
                                          foreground=COR_OK_FG)

    # -- saida --------------------------------------------------------------- #

    def _coletar(self):
        linha, _ = V.normalizar_linha(self._linha_atual())
        return linha

    def _salvar(self):
        self.resultado = self._coletar()
        self.adicionar_outro = False
        self.destroy()

    def _salvar_e_continuar(self):
        self.resultado = self._coletar()
        self.adicionar_outro = True
        self.destroy()

    def _cancelar(self):
        self.resultado = None
        self.destroy()


# --------------------------------------------------------------------------- #
# Dialogo: mapeamento de colunas (Modo B)
# --------------------------------------------------------------------------- #

NAO_USAR = '(nao usar)'


class DialogoMapeamento(tk.Toplevel):
    """Escolhe qual coluna da planilha bruta alimenta cada campo do Inter."""

    def __init__(self, pai, colunas, registros, mapa_sugerido, arquivo=''):
        tk.Toplevel.__init__(self, pai)
        self.title('Mapear colunas da planilha')
        self.transient(pai)
        self.resultado = None
        self.colunas = colunas

        quadro = ttk.Frame(self, padding=16)
        quadro.pack(fill='both', expand=True)

        ttk.Label(quadro, text='De qual coluna vem cada campo?',
                  font=('Segoe UI', 13, 'bold'),
                  foreground=COR_TITULO).grid(row=0, column=0, columnspan=2,
                                              sticky='w')
        ttk.Label(quadro,
                  text='Arquivo: {}  -  {} linha(s), {} coluna(s)'.format(
                      os.path.basename(arquivo), len(registros), len(colunas)),
                  font=('Segoe UI', 9), foreground='#555555').grid(
            row=1, column=0, columnspan=2, sticky='w', pady=(2, 12))

        self.vars = {}
        opcoes = [NAO_USAR] + list(colunas)
        linha_grid = 2
        for campo in V.CAMPOS:
            rotulo = V.ROTULOS[campo]
            if campo != 'seu_numero':
                rotulo += ' *'
            ttk.Label(quadro, text=rotulo, font=('Segoe UI', 9)).grid(
                row=linha_grid, column=0, sticky='w', pady=3)
            var = tk.StringVar(value=mapa_sugerido.get(campo) or NAO_USAR)
            self.vars[campo] = var
            ttk.Combobox(quadro, textvariable=var, values=opcoes,
                         state='readonly', width=45).grid(
                row=linha_grid, column=1, sticky='we', pady=3)
            linha_grid += 1

        quadro.columnconfigure(1, weight=1)

        extras = ttk.LabelFrame(quadro, text='Ajustes da importacao',
                                padding=10)
        extras.grid(row=linha_grid, column=0, columnspan=2, sticky='we',
                    pady=(14, 0))
        linha_grid += 1

        ttk.Label(extras, text='Data padrao (usada quando a linha nao tiver '
                               'data):').grid(row=0, column=0, sticky='w')
        self.var_data = tk.StringVar(value=date.today().strftime('%d/%m/%Y'))
        ttk.Entry(extras, textvariable=self.var_data, width=14).grid(
            row=0, column=1, sticky='w', padx=(8, 0))

        self.var_inferir = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            extras, variable=self.var_inferir,
            text='Deduzir "Tipo doc" e "Tipo de chave Pix" quando a planilha '
                 'nao trouxer essas colunas').grid(
            row=1, column=0, columnspan=2, sticky='w', pady=(8, 0))

        previa = ttk.LabelFrame(quadro, text='Previa da planilha de origem',
                                padding=6)
        previa.grid(row=linha_grid, column=0, columnspan=2, sticky='nsew',
                    pady=(14, 0))
        quadro.rowconfigure(linha_grid, weight=1)
        linha_grid += 1

        tv = ttk.Treeview(previa, columns=list(range(len(colunas))),
                          show='headings', height=5)
        for i, col in enumerate(colunas):
            tv.heading(i, text=col)
            tv.column(i, width=140, stretch=True, anchor='w')
        for reg in registros[:5]:
            tv.insert('', 'end',
                      values=[reg.get(c, '') for c in colunas])
        hsb = ttk.Scrollbar(previa, orient='horizontal', command=tv.xview)
        tv.configure(xscrollcommand=hsb.set)
        tv.pack(fill='both', expand=True)
        hsb.pack(fill='x')

        self.aviso = ttk.Label(quadro, text='', font=('Segoe UI', 9),
                               wraplength=700, justify='left')
        self.aviso.grid(row=linha_grid, column=0, columnspan=2, sticky='w',
                        pady=(10, 0))
        linha_grid += 1

        botoes = ttk.Frame(quadro)
        botoes.grid(row=linha_grid, column=0, columnspan=2, sticky='e',
                    pady=(12, 0))
        ttk.Button(botoes, text='Cancelar',
                   command=self._cancelar).pack(side='right', padx=(6, 0))
        ttk.Button(botoes, text='Importar',
                   command=self._confirmar).pack(side='right')

        for var in self.vars.values():
            var.trace_add('write', lambda *_a: self._checar())
        self._checar()

        self.bind('<Escape>', lambda e: self._cancelar())
        self.geometry('900x700')
        self.grab_set()

    def _mapa(self):
        return {c: ('' if v.get() == NAO_USAR else v.get())
                for c, v in self.vars.items()}

    def _checar(self):
        faltando = colunas_faltantes(self._mapa())
        if faltando:
            self.aviso.configure(
                text='Sem coluna de origem: {}. Da pra importar assim mesmo - '
                     'os campos ficam vazios e aparecem no painel de revisao.'
                     .format(', '.join(faltando)),
                foreground=COR_ANOMALIA_FG)
        else:
            self.aviso.configure(text='Todos os campos obrigatorios tem '
                                      'coluna de origem.',
                                 foreground=COR_OK_FG)

    def _confirmar(self):
        self.resultado = (self._mapa(), V.texto(self.var_data.get()),
                          bool(self.var_inferir.get()))
        self.destroy()

    def _cancelar(self):
        self.resultado = None
        self.destroy()


# --------------------------------------------------------------------------- #
# Dialogo: dados fixos da empresa para o CNAB 240
# --------------------------------------------------------------------------- #

CAMPOS_CONFIG_EMPRESA = [
    ('cnpj', 'CNPJ da empresa (14 digitos)'),
    ('nome_empresa', 'Nome da empresa (max. 30 caracteres)'),
    ('conta', 'Conta corrente'),
    ('conta_dv', 'Digito verificador da conta'),
    ('rua', 'Rua/Avenida'),
    ('numero', 'Numero'),
    ('complemento', 'Complemento'),
    ('cidade', 'Cidade'),
    ('cep', 'CEP (8 digitos)'),
    ('uf', 'UF'),
    ('tipo_servico', 'Tipo de servico ("20"=Fornecedor, "98"=Diversos)'),
    ('codigo_convenio', 'Codigo no nome do arquivo (padrao "001")'),
    ('sequencial_arquivo', 'Proximo numero de remessa (sequencial)'),
]


class DialogoConfigEmpresa(tk.Toplevel):
    """
    Dados fixos do pagador para o arquivo de remessa CNAB 240 - nao vem da
    planilha de pagamentos, e sim de config_empresa.json ao lado do app.
    """

    def __init__(self, pai):
        tk.Toplevel.__init__(self, pai)
        self.title('Configurar dados da empresa (CNAB 240)')
        self.resizable(False, False)
        self.transient(pai)
        self.resultado = None

        cfg = C240.carregar_config()

        quadro = ttk.Frame(self, padding=16)
        quadro.pack(fill='both', expand=True)

        ttk.Label(quadro, text='Dados fixos do pagador',
                  font=('Segoe UI', 13, 'bold'),
                  foreground=COR_TITULO).grid(row=0, column=0, columnspan=2,
                                              sticky='w', pady=(0, 4))
        ttk.Label(quadro,
                  text='Usados no Header de Arquivo e no Header de Lote do '
                       'CNAB 240. Confirme com o suporte do Inter antes do '
                       'primeiro envio real, principalmente o "Tipo de '
                       'servico".',
                  font=('Segoe UI', 8), foreground='#555555', wraplength=460,
                  justify='left').grid(row=1, column=0, columnspan=2,
                                       sticky='w', pady=(0, 10))

        self.vars = {}
        linha_grid = 2
        for campo, rotulo in CAMPOS_CONFIG_EMPRESA:
            ttk.Label(quadro, text=rotulo, font=('Segoe UI', 9)).grid(
                row=linha_grid, column=0, sticky='w', pady=(4, 0))
            var = tk.StringVar(value=str(cfg.get(campo, '')))
            self.vars[campo] = var
            ttk.Entry(quadro, textvariable=var, width=36,
                      font=('Segoe UI', 10)).grid(
                row=linha_grid, column=1, sticky='we', pady=(4, 0))
            linha_grid += 1

        quadro.columnconfigure(1, weight=1)

        self.aviso = ttk.Label(quadro, text='', font=('Segoe UI', 9),
                               wraplength=460, justify='left',
                               foreground=COR_ERRO_FG)
        self.aviso.grid(row=linha_grid, column=0, columnspan=2, sticky='w',
                        pady=(10, 0))
        linha_grid += 1

        botoes = ttk.Frame(quadro)
        botoes.grid(row=linha_grid, column=0, columnspan=2, sticky='e',
                    pady=(14, 0))
        ttk.Button(botoes, text='Cancelar',
                   command=self._cancelar).pack(side='right', padx=(6, 0))
        ttk.Button(botoes, text='Salvar',
                   command=self._salvar).pack(side='right')

        self.bind('<Escape>', lambda e: self._cancelar())
        self.grab_set()
        self.update_idletasks()
        px = pai.winfo_rootx() + max((pai.winfo_width() - self.winfo_width()) // 2, 0)
        py = pai.winfo_rooty() + 40
        self.geometry('+{}+{}'.format(px, py))

    def _coletar(self):
        return {campo: var.get().strip() for campo, var in self.vars.items()}

    def _salvar(self):
        cfg = self._coletar()
        try:
            cfg['sequencial_arquivo'] = int(cfg.get('sequencial_arquivo') or 1)
        except ValueError:
            self.aviso.configure(
                text='"Proximo numero de remessa" precisa ser um numero '
                     'inteiro.')
            return

        erros = C240.validar_config(cfg)
        if erros:
            if not messagebox.askyesno(
                    'Dados incompletos',
                    'Ainda faltam dados obrigatorios:\n\n- {}\n\nSalvar '
                    'mesmo assim? (nao sera possivel gerar o CNAB 240 ate '
                    'completar)'.format('\n- '.join(erros)),
                    parent=self):
                return

        C240.salvar_config(cfg)
        self.resultado = cfg
        self.destroy()

    def _cancelar(self):
        self.resultado = None
        self.destroy()


# --------------------------------------------------------------------------- #
# Dialogo: envio de pagamentos via API do Inter (dinheiro de verdade)
# --------------------------------------------------------------------------- #

class DialogoEnvioAPI(tk.Toplevel):
    """
    Envia os pagamentos, um POST /pix por vez, numa thread separada (a API
    limita a 1 chamada/segundo - travaria a janela por dezenas de segundos
    se rodasse na thread principal). A thread so se comunica com a tela por
    uma Queue; o Tkinter em si so e tocado pelo metodo _checar_fila, que
    roda via self.after() na thread principal - nunca direto da thread de
    rede.
    """

    def __init__(self, pai, pagamentos, cred):
        tk.Toplevel.__init__(self, pai)
        self.title('Enviando pagamentos via API do Inter')
        self.resizable(True, True)
        self.transient(pai)
        self.pagamentos = pagamentos
        self.cred = cred
        self.resultados = []
        self._fila = queue.Queue()
        self._terminado = False

        quadro = ttk.Frame(self, padding=14)
        quadro.pack(fill='both', expand=True)

        self.lbl_progresso = ttk.Label(
            quadro, text='Enviando 0 de {}...'.format(len(pagamentos)),
            font=('Segoe UI', 11, 'bold'), foreground=COR_TITULO)
        self.lbl_progresso.pack(anchor='w')

        colunas = ('numero', 'nome', 'valor', 'status', 'detalhe')
        self.tree = ttk.Treeview(quadro, columns=colunas, show='headings',
                                 height=16)
        for cid, titulo, largura in (
                ('numero', '#', 40), ('nome', 'Nome', 200),
                ('valor', 'Valor', 90), ('status', 'Status', 110),
                ('detalhe', 'Codigo / erro', 400)):
            self.tree.heading(cid, text=titulo)
            self.tree.column(cid, width=largura,
                             anchor='center' if cid in ('numero', 'status') else 'w',
                             stretch=(cid == 'detalhe'))
        self.tree.tag_configure('ok', background=COR_OK_BG)
        self.tree.tag_configure('erro', background=COR_ERRO_BG)
        self.tree.tag_configure('chave_nao_cadastrada', background=COR_ANOMALIA_BG)
        self.tree.pack(fill='both', expand=True, pady=(10, 10))

        botoes = ttk.Frame(quadro)
        botoes.pack(fill='x')
        self.btn_fechar = ttk.Button(botoes, text='Fechar', state='disabled',
                                     command=self._fechar)
        self.btn_fechar.pack(side='right')
        self.btn_csv = ttk.Button(botoes, text='Exportar resultado (.csv)...',
                                  state='disabled', command=self._exportar_csv)
        self.btn_csv.pack(side='right', padx=(0, 6))

        self.protocol('WM_DELETE_WINDOW', self._impedir_fechar_durante_envio)
        self.geometry('820x500')
        self.grab_set()

        thread = threading.Thread(target=self._enviar_em_thread, daemon=True)
        thread.start()
        self.after(100, self._checar_fila)

    def _impedir_fechar_durante_envio(self):
        if not self._terminado:
            messagebox.showinfo(
                'Envio em andamento',
                'Aguarde o envio terminar antes de fechar esta janela.',
                parent=self)
            return
        self._fechar()

    def _enviar_em_thread(self):
        def progresso(i, total, resultado):
            self._fila.put(('item', i, total, resultado))
        resultados = IAPI.enviar_lote(self.pagamentos, self.cred,
                                      progresso=progresso)
        self._fila.put(('fim', resultados))

    def _checar_fila(self):
        try:
            while True:
                item = self._fila.get_nowait()
                if item[0] == 'item':
                    _, i, total, resultado = item
                    self._mostrar_resultado(i, total, resultado)
                elif item[0] == 'fim':
                    self._finalizar(item[1])
                    return
        except queue.Empty:
            pass
        if not self._terminado:
            self.after(150, self._checar_fila)

    def _mostrar_resultado(self, i, total, resultado):
        self.lbl_progresso.configure(text='Enviando {} de {}...'.format(i, total))
        linha = resultado['linha']
        valor_fmt = V.formata_valor_exibicao(linha.get('valor'))
        if resultado['ok']:
            status = resultado['resposta'].get('tipoRetorno', 'OK')
            detalhe = resultado['resposta'].get('codigoSolicitacao', '')
            tag = 'ok'
        else:
            detalhe = resultado['erro']
            if IAPI.classificar_erro(detalhe) == 'CHAVE_NAO_CADASTRADA':
                status = 'CHAVE NAO CADASTRADA'
                tag = 'chave_nao_cadastrada'
            else:
                status = 'ERRO'
                tag = 'erro'
        self.tree.insert('', 'end', tags=(tag,), values=(
            resultado['numero'], linha.get('nome', ''), valor_fmt, status,
            detalhe))
        self.tree.see(self.tree.get_children()[-1])

    def _finalizar(self, resultados):
        self.resultados = resultados
        self._terminado = True
        n_ok = sum(1 for r in resultados if r['ok'])
        n_chave = sum(1 for r in resultados if not r['ok'] and
                     IAPI.classificar_erro(r['erro']) == 'CHAVE_NAO_CADASTRADA')
        n_erro = len(resultados) - n_ok
        texto = 'Concluido: {} enviado(s), {} erro(s)'.format(n_ok, n_erro)
        if n_chave:
            texto += ' ({} por chave Pix nao cadastrada)'.format(n_chave)
        self.lbl_progresso.configure(
            text=texto + '.',
            foreground=(COR_ERRO_FG if n_erro else COR_OK_FG))
        self.btn_fechar.configure(state='normal')
        self.btn_csv.configure(state='normal')

    def _exportar_csv(self):
        caminho = filedialog.asksaveasfilename(
            parent=self, title='Exportar resultado do envio',
            defaultextension='.csv',
            initialfile='resultado_envio_pix_api.csv',
            filetypes=[('CSV', '*.csv')])
        if not caminho:
            return
        try:
            IAPI.exportar_resultados(caminho, self.resultados)
        except Exception as exc:
            messagebox.showerror('Falha ao exportar', str(exc), parent=self)
            return
        messagebox.showinfo('Exportado', 'Resultado salvo em:\n{}'.format(caminho),
                            parent=self)

    def _fechar(self):
        self.destroy()


# --------------------------------------------------------------------------- #
# Dialogo: historico de envios via API (log_envios_pix.jsonl)
# --------------------------------------------------------------------------- #

class DialogoHistoricoEnvios(tk.Toplevel):
    """
    Le log_envios_pix.jsonl (gravado por inter_api.registrar_log a cada
    envio, seja pelo app ou por teste_envio_real.py) e mostra tudo numa
    tabela, com destaque para "chave Pix nao cadastrada" - o caso mais
    comum e mais acionavel (o favorecido so precisa cadastrar a chave).
    """

    def __init__(self, pai):
        tk.Toplevel.__init__(self, pai)
        self.title('Historico de envios via API do Inter')
        self.transient(pai)

        quadro = ttk.Frame(self, padding=14)
        quadro.pack(fill='both', expand=True)

        topo = ttk.Frame(quadro)
        topo.pack(fill='x', pady=(0, 8))
        ttk.Label(topo, text='Historico de envios via API',
                  font=('Segoe UI', 13, 'bold'),
                  foreground=COR_TITULO).pack(side='left')

        self.var_so_problemas = tk.BooleanVar(value=False)
        ttk.Checkbutton(topo, text='Mostrar so chaves nao cadastradas / erros',
                       variable=self.var_so_problemas,
                       command=self._recarregar).pack(side='right')

        colunas = ('quando', 'nome', 'chave', 'valor', 'status', 'detalhe')
        self.tree = ttk.Treeview(quadro, columns=colunas, show='headings',
                                 height=18)
        for cid, titulo, largura in (
                ('quando', 'Quando', 140), ('nome', 'Nome', 170),
                ('chave', 'Chave Pix', 170), ('valor', 'Valor', 80),
                ('status', 'Status', 150), ('detalhe', 'Detalhe', 300)):
            self.tree.heading(cid, text=titulo)
            self.tree.column(
                cid, width=largura,
                anchor='w' if cid in ('nome', 'chave', 'detalhe') else 'center',
                stretch=(cid == 'detalhe'))
        self.tree.tag_configure('ok', background=COR_OK_BG)
        self.tree.tag_configure('chave_nao_cadastrada', background=COR_ANOMALIA_BG)
        self.tree.tag_configure('erro', background=COR_ERRO_BG)
        self.tree.pack(fill='both', expand=True)

        self.lbl_vazio = ttk.Label(
            quadro, text='Nenhum envio registrado ainda.',
            font=('Segoe UI', 9), foreground='#8a8a8a')

        botoes = ttk.Frame(quadro)
        botoes.pack(fill='x', pady=(10, 0))
        ttk.Button(botoes, text='Abrir arquivo de log...',
                  command=self._abrir_arquivo).pack(side='left')
        ttk.Button(botoes, text='Atualizar',
                  command=self._recarregar).pack(side='left', padx=6)
        ttk.Button(botoes, text='Fechar', command=self.destroy).pack(side='right')

        self.bind('<Escape>', lambda e: self.destroy())
        self.geometry('900x560')
        self._recarregar()
        self.grab_set()

    def _recarregar(self):
        self.tree.delete(*self.tree.get_children())
        registros = IAPI.ler_log()
        so_problemas = self.var_so_problemas.get()

        self.lbl_vazio.pack_forget()
        if not registros:
            self.lbl_vazio.pack(anchor='w', pady=(4, 0))
            return

        tags_por_categoria = {'OK': 'ok', 'CHAVE_NAO_CADASTRADA': 'chave_nao_cadastrada'}
        for r in reversed(registros):  # mais recente primeiro
            categoria = r.get('categoria', 'OK')
            if so_problemas and categoria == 'OK':
                continue
            tag = tags_por_categoria.get(categoria, 'erro')
            status = r.get('status', '')
            if categoria == 'CHAVE_NAO_CADASTRADA':
                status = 'CHAVE NAO CADASTRADA'
            quando = r.get('quando', '').replace('T', ' ')[:16]
            self.tree.insert('', 'end', tags=(tag,), values=(
                quando, r.get('nome', ''), r.get('chave', ''),
                V.formata_valor_exibicao(r.get('valor', '')), status,
                r.get('detalhe', '')))

    def _abrir_arquivo(self):
        caminho = IAPI.caminho_log()
        if not os.path.exists(caminho):
            messagebox.showinfo(
                'Historico de envios',
                'Nenhum envio registrado ainda.\nO log seria criado em:\n{}'
                .format(caminho), parent=self)
            return
        try:
            os.startfile(caminho)
        except Exception:
            messagebox.showinfo('Historico de envios',
                                'Log em:\n{}'.format(caminho), parent=self)


# --------------------------------------------------------------------------- #
# Janela principal
# --------------------------------------------------------------------------- #

COLUNAS_TABELA = [
    ('n', '#', 45),
    ('nome', 'Nome do favorecido', 220),
    ('tipo_chave', 'Tipo chave', 90),
    ('chave', 'Chave Pix', 220),
    ('tipo_doc', 'Tipo doc', 70),
    ('documento', 'CPF/CNPJ', 130),
    ('valor', 'Valor (R$)', 95),
    ('data', 'Data pagto', 90),
    ('seu_numero', 'Seu numero', 110),
    ('status', 'Status', 90),
]


class AppPix(tk.Tk):

    def __init__(self):
        tk.Tk.__init__(self)
        self.title(APP_TITULO)
        self.geometry('1220x780')
        self.minsize(1000, 620)
        self.configure(bg=COR_FUNDO)

        self.linhas = []
        self.correcoes = []
        self.alertas = []

        self.var_valor_texto = tk.BooleanVar(value=False)
        self.var_aba_correcoes = tk.BooleanVar(value=True)

        self._estilo()
        self._menu()
        self._cabecalho()
        self._barra_acoes()
        self._tabela()
        self._painel_revisao()
        self._rodape()

        self.protocol('WM_DELETE_WINDOW', self._sair)
        self.bind('<Delete>', lambda e: self.remover_selecionada())
        self.bind('<Control-n>', lambda e: self.adicionar_favorecido())
        self.bind('<Control-o>', lambda e: self.importar_planilha())
        self.bind('<Control-s>', lambda e: self.gerar_planilha())
        self.bind('<Control-r>', lambda e: self.gerar_cnab240())
        self.bind('<Control-e>', lambda e: self.enviar_via_api())

        self.atualizar()

    # -- construcao da interface --------------------------------------------- #

    def _estilo(self):
        s = ttk.Style(self)
        try:
            s.theme_use('vista')
        except tk.TclError:
            pass
        s.configure('.', font=('Segoe UI', 9))
        s.configure('Treeview', rowheight=24, font=('Segoe UI', 9))
        s.configure('Treeview.Heading', font=('Segoe UI', 9, 'bold'))
        s.configure('Titulo.TLabel', font=('Segoe UI', 15, 'bold'),
                    foreground=COR_TITULO, background=COR_FUNDO)
        s.configure('Sub.TLabel', font=('Segoe UI', 9),
                    foreground='#555555', background=COR_FUNDO)
        s.configure('Gerar.TButton', font=('Segoe UI', 10, 'bold'))

    def _menu(self):
        barra = tk.Menu(self)
        arquivo = tk.Menu(barra, tearoff=0)
        arquivo.add_command(label='Adicionar favorecido...\tCtrl+N',
                            command=self.adicionar_favorecido)
        arquivo.add_command(label='Importar planilha bruta...\tCtrl+O',
                            command=self.importar_planilha)
        arquivo.add_command(label='Importar por caminho (digitado)...',
                            command=self.importar_por_caminho)
        arquivo.add_separator()
        arquivo.add_command(label='Gerar planilha do Inter...\tCtrl+S',
                            command=self.gerar_planilha)
        arquivo.add_command(label='Salvar modelo em branco...',
                            command=self.salvar_modelo)
        arquivo.add_separator()
        arquivo.add_command(label='Sair', command=self._sair)
        barra.add_cascade(label='Arquivo', menu=arquivo)

        cnab = tk.Menu(barra, tearoff=0)
        cnab.add_command(label='Configurar dados da empresa...',
                         command=self.configurar_empresa)
        cnab.add_command(label='Gerar arquivo de remessa (.REM)...\tCtrl+R',
                         command=self.gerar_cnab240)
        barra.add_cascade(label='CNAB 240', menu=cnab)

        api = tk.Menu(barra, tearoff=0)
        api.add_command(label='Enviar pagamentos via API do Inter...\tCtrl+E',
                        command=self.enviar_via_api)
        api.add_command(label='Ver historico de envios...',
                        command=self.ver_historico_envios)
        barra.add_cascade(label='Pix via API', menu=api)

        ajuda = tk.Menu(barra, tearoff=0)
        ajuda.add_command(label='Como usar', command=self.mostrar_ajuda)
        ajuda.add_command(label='Abrir log de erros',
                          command=self.abrir_log)
        barra.add_cascade(label='Ajuda', menu=ajuda)
        self.config(menu=barra)

    def _cabecalho(self):
        f = tk.Frame(self, bg=COR_FUNDO)
        f.pack(fill='x', padx=14, pady=(12, 4))
        ttk.Label(f, text='Pagamentos Pix em lote - Banco Inter Empresas',
                  style='Titulo.TLabel').pack(anchor='w')
        ttk.Label(f, text='Digite os favorecidos ou importe uma planilha, '
                          'revise os alertas e gere o arquivo de importacao.',
                  style='Sub.TLabel').pack(anchor='w')

    def _barra_acoes(self):
        f = tk.Frame(self, bg=COR_FUNDO)
        f.pack(fill='x', padx=14, pady=(8, 4))
        ttk.Button(f, text='+ Adicionar favorecido',
                   command=self.adicionar_favorecido).pack(side='left')
        ttk.Button(f, text='Importar planilha bruta...',
                   command=self.importar_planilha).pack(side='left', padx=6)
        ttk.Separator(f, orient='vertical').pack(side='left', fill='y', padx=8)
        ttk.Button(f, text='Editar',
                   command=self.editar_selecionada).pack(side='left')
        ttk.Button(f, text='Duplicar',
                   command=self.duplicar_selecionada).pack(side='left', padx=6)
        ttk.Button(f, text='Remover',
                   command=self.remover_selecionada).pack(side='left')
        ttk.Button(f, text='Limpar tudo',
                   command=self.limpar_tudo).pack(side='left', padx=6)

    def _tabela(self):
        f = tk.Frame(self, bg=COR_FUNDO)
        f.pack(fill='both', expand=True, padx=14, pady=(6, 0))

        ids = [c[0] for c in COLUNAS_TABELA]
        self.tree = ttk.Treeview(f, columns=ids, show='headings',
                                 selectmode='extended')
        for cid, titulo, largura in COLUNAS_TABELA:
            self.tree.heading(cid, text=titulo)
            anchor = 'center' if cid in ('n', 'status', 'tipo_doc') else 'w'
            if cid == 'valor':
                anchor = 'e'
            self.tree.column(cid, width=largura, anchor=anchor,
                             stretch=(cid in ('nome', 'chave')))

        vsb = ttk.Scrollbar(f, orient='vertical', command=self.tree.yview)
        hsb = ttk.Scrollbar(f, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)

        self.tree.tag_configure(V.NIVEL_ERRO, background=COR_ERRO_BG)
        self.tree.tag_configure(V.NIVEL_ANOMALIA, background=COR_ANOMALIA_BG)
        self.tree.tag_configure(V.NIVEL_AVISO, background=COR_AVISO_BG)
        self.tree.tag_configure('ok', background=COR_OK_BG)

        self.tree.bind('<Double-1>', lambda e: self.editar_selecionada())

    def _painel_revisao(self):
        f = tk.Frame(self, bg=COR_FUNDO)
        f.pack(fill='both', padx=14, pady=(10, 0))

        self.abas = ttk.Notebook(f)
        self.abas.pack(fill='both', expand=True)

        # --- alertas
        aba1 = ttk.Frame(self.abas)
        self.abas.add(aba1, text='Revisao')
        self.tv_alertas = ttk.Treeview(
            aba1, columns=('linha', 'campo', 'nivel', 'msg'),
            show='headings', height=8)
        for cid, titulo, larg, anc in (
                ('linha', 'Linha', 55, 'center'),
                ('campo', 'Campo', 150, 'w'),
                ('nivel', 'Tipo', 90, 'center'),
                ('msg', 'O que esta errado', 800, 'w')):
            self.tv_alertas.heading(cid, text=titulo)
            self.tv_alertas.column(cid, width=larg, anchor=anc,
                                   stretch=(cid == 'msg'))
        vsb1 = ttk.Scrollbar(aba1, orient='vertical',
                             command=self.tv_alertas.yview)
        self.tv_alertas.configure(yscrollcommand=vsb1.set)
        self.tv_alertas.pack(side='left', fill='both', expand=True)
        vsb1.pack(side='right', fill='y')
        self.tv_alertas.tag_configure(V.NIVEL_ERRO, background=COR_ERRO_BG)
        self.tv_alertas.tag_configure(V.NIVEL_ANOMALIA,
                                      background=COR_ANOMALIA_BG)
        self.tv_alertas.tag_configure(V.NIVEL_AVISO, background=COR_AVISO_BG)
        self.tv_alertas.bind('<Double-1>', self._ir_para_linha_do_alerta)

        # --- correcoes
        aba2 = ttk.Frame(self.abas)
        self.abas.add(aba2, text='Correcoes automaticas')
        self.tv_correcoes = ttk.Treeview(
            aba2, columns=('linha', 'campo', 'de', 'para', 'motivo'),
            show='headings', height=8)
        for cid, titulo, larg in (('linha', 'Linha', 55),
                                  ('campo', 'Campo', 150),
                                  ('de', 'Original', 200),
                                  ('para', 'Gravado', 200),
                                  ('motivo', 'Motivo', 500)):
            self.tv_correcoes.heading(cid, text=titulo)
            self.tv_correcoes.column(
                cid, width=larg, anchor='center' if cid == 'linha' else 'w',
                stretch=(cid == 'motivo'))
        vsb2 = ttk.Scrollbar(aba2, orient='vertical',
                             command=self.tv_correcoes.yview)
        self.tv_correcoes.configure(yscrollcommand=vsb2.set)
        self.tv_correcoes.pack(side='left', fill='both', expand=True)
        vsb2.pack(side='right', fill='y')

    def _rodape(self):
        f = tk.Frame(self, bg=COR_FUNDO)
        # before=: o rodape reserva espaco antes da tabela, senao some em janela baixa
        f.pack(side='bottom', fill='x', padx=14, pady=10,
               before=self.tree.master)

        self.lbl_resumo = ttk.Label(f, text='', font=('Segoe UI', 10),
                                    background=COR_FUNDO, justify='left')
        self.lbl_resumo.pack(side='top', anchor='w', pady=(0, 6))

        opcoes = ttk.LabelFrame(f, text='Formato do valor na planilha',
                                padding=8)
        opcoes.pack(side='left')
        ttk.Radiobutton(opcoes, text='Numero com 2 casas (padrao)',
                        variable=self.var_valor_texto, value=False).pack(
            anchor='w')
        ttk.Radiobutton(opcoes, text='Texto "150,00"',
                        variable=self.var_valor_texto, value=True).pack(
            anchor='w')

        ttk.Checkbutton(opcoes, text='Incluir aba "Correcoes" no arquivo',
                        variable=self.var_aba_correcoes).pack(anchor='w')

        ttk.Button(f, text='Gerar planilha', style='Gerar.TButton',
                   command=self.gerar_planilha).pack(side='right', ipadx=14,
                                                     ipady=6)
        ttk.Button(f, text='Enviar todos via API', style='Gerar.TButton',
                   command=self.enviar_via_api).pack(side='right', ipadx=14,
                                                     ipady=6, padx=(0, 8))
        btn_sel = ttk.Button(f, text='Enviar selecionados',
                             style='Gerar.TButton',
                             command=self.enviar_selecionados)
        btn_sel.pack(side='right', ipadx=14, ipady=6, padx=(0, 8))
        self.tree.bind('<<TreeviewSelect>>', lambda e: btn_sel.configure(
            text='Enviar selecionados ({})'.format(len(self.tree.selection()))
            if self.tree.selection() else 'Enviar selecionados'))

    def report_callback_exception(self, exc, val, tb):
        """
        Qualquer erro nao previsto dentro de um callback do Tk cai aqui:
        grava no log, avisa e mantem a janela aberta com a tabela intacta.
        """
        caminho, texto = registrar_erro('erro em callback', (exc, val, tb))
        try:
            messagebox.showerror(
                'Erro inesperado',
                'Algo deu errado, mas o app continua aberto e as {} linha(s) '
                'da tabela estao intactas.\n\n{}\n\nDetalhes completos em:\n{}'
                .format(len(self.linhas), texto.strip().splitlines()[-1],
                        caminho),
                parent=self)
        except Exception:
            sys.stderr.write(texto)

    # -- estado / atualizacao -------------------------------------------------#

    def atualizar(self):
        """Revalida tudo e redesenha tabela, painel de revisao e resumo."""
        self.alertas = V.validar_tudo(self.linhas)
        niveis = V.niveis_por_linha(self.alertas)

        self.tree.delete(*self.tree.get_children())
        for i, linha in enumerate(self.linhas, start=1):
            nivel = niveis.get(i, '')
            status = TEXTO_NIVEL.get(nivel, 'ok')
            self.tree.insert(
                '', 'end', iid=str(i), tags=(nivel or 'ok',),
                values=(i,
                        linha.get('nome', ''),
                        linha.get('tipo_chave', ''),
                        linha.get('chave', ''),
                        linha.get('tipo_doc', ''),
                        V.formata_documento(linha.get('documento', '')),
                        V.formata_valor_exibicao(linha.get('valor', '')),
                        linha.get('data', ''),
                        linha.get('seu_numero', ''),
                        status))

        self.tv_alertas.delete(*self.tv_alertas.get_children())
        for a in self.alertas:
            self.tv_alertas.insert(
                '', 'end', tags=(a.nivel,),
                values=(a.linha, a.rotulo_campo,
                        TEXTO_NIVEL.get(a.nivel, a.nivel), a.mensagem))

        self.tv_correcoes.delete(*self.tv_correcoes.get_children())
        for c in self.correcoes:
            self.tv_correcoes.insert(
                '', 'end',
                values=(c.linha, c.campo, c.de or '(vazio)',
                        c.para or '(vazio)', c.motivo))

        qtd, total = V.resumo(self.linhas)
        n_erros = sum(1 for a in self.alertas if a.nivel == V.NIVEL_ERRO)
        n_anom = sum(1 for a in self.alertas if a.nivel == V.NIVEL_ANOMALIA)
        n_avisos = sum(1 for a in self.alertas if a.nivel == V.NIVEL_AVISO)

        self.lbl_resumo.configure(
            text='{} linha(s)   |   Total R$ {}   |   {} erro(s), '
                 '{} anomalia(s), {} aviso(s)'.format(
                     qtd, V.formata_valor_texto(total),
                     n_erros, n_anom, n_avisos),
            foreground=COR_ERRO_FG if (n_erros or n_anom) else COR_OK_FG)

        self.abas.tab(0, text='Revisao ({})'.format(len(self.alertas)))
        self.abas.tab(1, text='Correcoes automaticas ({})'.format(
            len(self.correcoes)))

    def _selecionadas(self):
        return sorted(int(i) for i in self.tree.selection())

    def _ir_para_linha_do_alerta(self, _evento=None):
        sel = self.tv_alertas.selection()
        if not sel:
            return
        numero = self.tv_alertas.item(sel[0], 'values')[0]
        if self.tree.exists(str(numero)):
            self.tree.selection_set(str(numero))
            self.tree.see(str(numero))
            self.tree.focus(str(numero))

    # -- modo A: digitacao manual --------------------------------------------#

    def adicionar_favorecido(self):
        while True:
            dlg = DialogoFavorecido(self)
            self.wait_window(dlg)
            if dlg.resultado is None:
                break
            self.linhas.append(dlg.resultado)
            self.atualizar()
            self.tree.see(str(len(self.linhas)))
            if not dlg.adicionar_outro:
                break

    def editar_selecionada(self):
        sel = self._selecionadas()
        if not sel:
            messagebox.showinfo(APP_TITULO,
                                'Selecione uma linha para editar.', parent=self)
            return
        idx = sel[0]
        dlg = DialogoFavorecido(self, dict(self.linhas[idx - 1]),
                                titulo='Editar favorecido (linha {})'.format(idx))
        self.wait_window(dlg)
        if dlg.resultado is not None:
            self.linhas[idx - 1] = dlg.resultado
            self.atualizar()
            if self.tree.exists(str(idx)):
                self.tree.selection_set(str(idx))

    def duplicar_selecionada(self):
        sel = self._selecionadas()
        if not sel:
            messagebox.showinfo(APP_TITULO,
                                'Selecione uma linha para duplicar.',
                                parent=self)
            return
        for idx in sel:
            self.linhas.append(dict(self.linhas[idx - 1]))
        self.atualizar()

    def remover_selecionada(self):
        sel = self._selecionadas()
        if not sel:
            return
        if not messagebox.askyesno(
                APP_TITULO,
                'Remover {} linha(s) da tabela?'.format(len(sel)),
                parent=self):
            return
        for idx in reversed(sel):
            del self.linhas[idx - 1]
        self.correcoes = [c for c in self.correcoes if c.linha not in sel]
        self.atualizar()

    def limpar_tudo(self):
        if not self.linhas:
            return
        if messagebox.askyesno(APP_TITULO,
                               'Apagar todas as {} linhas da tabela?'.format(
                                   len(self.linhas)), parent=self):
            self.linhas = []
            self.correcoes = []
            self.atualizar()

    # -- modo B: importacao ---------------------------------------------------#

    def importar_planilha(self):
        log_evento('--- importar: abrindo dialogo de arquivo')
        try:
            caminho = filedialog.askopenfilename(
                parent=self, title='Escolha a planilha bruta',
                filetypes=[('Planilhas e CSV',
                            '*.xlsx *.xlsm *.xls *.csv *.txt'),
                           ('Excel', '*.xlsx *.xlsm *.xls'),
                           ('CSV', '*.csv *.txt'),
                           ('Todos os arquivos', '*.*')])
        except Exception as exc:
            log, _ = registrar_erro('askopenfilename')
            messagebox.showerror(
                'Nao foi possivel abrir o seletor de arquivos',
                'O dialogo do Windows falhou:\n{}\n\nUse Arquivo > Importar '
                'por caminho... para digitar o caminho da planilha.\n\n'
                'Detalhes em:\n{}'.format(exc, log), parent=self)
            return
        if not caminho:
            log_evento('importar: cancelado pelo usuario')
            return
        self._importar_de(caminho)

    def importar_por_caminho(self):
        """Alternativa quando o dialogo nativo do Windows nao coopera."""
        from tkinter import simpledialog
        caminho = simpledialog.askstring(
            'Importar por caminho',
            'Cole o caminho completo da planilha:', parent=self)
        if not caminho:
            return
        self._importar_de(V.texto(caminho).strip('"').strip())

    def _importar_de(self, caminho):
        log_evento('importar: arquivo escolhido: {}'.format(caminho))

        try:
            self.config(cursor='wait')
            self.update_idletasks()
            log_evento('importar: lendo arquivo (import do pandas acontece '
                       'aqui)')
            try:
                colunas, registros = ler_arquivo_bruto(caminho)
            finally:
                self.config(cursor='')
            log_evento('importar: lido - {} coluna(s), {} linha(s)'.format(
                len(colunas), len(registros)))
        except ErroPlanilha as exc:
            messagebox.showerror('Nao foi possivel importar', str(exc),
                                 parent=self)
            return
        except Exception as exc:                     # nunca quebra o app
            log, _ = registrar_erro('ler_arquivo_bruto: {}'.format(caminho))
            messagebox.showerror(
                'Nao foi possivel importar',
                'Erro inesperado ao ler o arquivo:\n{}\n\nDetalhes em:\n{}'
                .format(exc, log), parent=self)
            return

        if len(registros) > 2000 and not messagebox.askyesno(
                APP_TITULO,
                'A planilha tem {} linhas. Importar tudo pode deixar a janela '
                'lenta por alguns segundos.\n\nContinuar?'.format(
                    len(registros)), parent=self):
            return

        mapa = sugerir_mapeamento(colunas)
        faltando = colunas_faltantes(mapa)
        data_padrao = date.today().strftime('%d/%m/%Y')
        inferir = True

        if faltando:
            log_evento('importar: abrindo tela de mapeamento ({} sem origem)'
                       .format(len(faltando)))
            try:
                dlg = DialogoMapeamento(self, colunas, registros, mapa, caminho)
            except Exception as exc:
                log, _ = registrar_erro('DialogoMapeamento: {}'.format(caminho))
                messagebox.showerror(
                    'Nao foi possivel importar',
                    'Erro ao montar a tela de mapeamento:\n{}\n\nDetalhes em:'
                    '\n{}'.format(exc, log), parent=self)
                return
            self.wait_window(dlg)
            if dlg.resultado is None:
                log_evento('importar: mapeamento cancelado')
                return
            mapa, data_padrao, inferir = dlg.resultado
            log_evento('importar: mapeamento confirmado')

        try:
            base = len(self.linhas)
            self.config(cursor='wait')
            self.update_idletasks()
            try:
                novas, correcoes = aplicar_mapeamento(
                    registros, mapa, data_padrao=data_padrao, inferir=inferir)
            finally:
                self.config(cursor='')
        except Exception as exc:
            log, _ = registrar_erro('aplicar_mapeamento: {}'.format(caminho))
            messagebox.showerror(
                'Nao foi possivel importar',
                'Erro ao converter os dados:\n{}\n\nDetalhes em:\n{}'.format(
                    exc, log), parent=self)
            return

        for c in correcoes:
            c.linha += base
        self.linhas.extend(novas)
        self.correcoes.extend(correcoes)

        try:
            self.config(cursor='wait')
            self.update_idletasks()
            log_evento('importar: redesenhando tabela com {} linha(s)'.format(
                len(self.linhas)))
            try:
                self.atualizar()
            finally:
                self.config(cursor='')
            log_evento('importar: concluido')
        except Exception as exc:
            # dados ja importados nao se perdem: desfaz so a exibicao
            log, _ = registrar_erro('atualizar apos importar: {}'.format(
                caminho))
            messagebox.showerror(
                'Erro ao exibir os dados importados',
                'As {} linhas foram lidas, mas a tabela nao pode ser '
                'redesenhada:\n{}\n\nDetalhes em:\n{}'.format(
                    len(novas), exc, log), parent=self)
            return

        ainda_faltando = colunas_faltantes(mapa)
        msg = '{} linha(s) importada(s) de:\n{}'.format(
            len(novas), os.path.basename(caminho))
        if ainda_faltando:
            msg += ('\n\nSem coluna de origem: {}.\nEsses campos ficaram '
                    'vazios - veja a aba Revisao.'.format(
                        ', '.join(ainda_faltando)))
        if correcoes:
            msg += '\n\n{} ajuste(s) automatico(s) na aba "Correcoes ' \
                   'automaticas".'.format(len(correcoes))
        messagebox.showinfo(APP_TITULO, msg, parent=self)

    # -- geracao ---------------------------------------------------------------#

    def gerar_planilha(self):
        if not self.linhas:
            messagebox.showwarning(
                APP_TITULO,
                'Nao ha nenhuma linha para gerar. Adicione favorecidos ou '
                'importe uma planilha.', parent=self)
            return

        n_erros = sum(1 for a in self.alertas if a.nivel == V.NIVEL_ERRO)
        n_anom = sum(1 for a in self.alertas if a.nivel == V.NIVEL_ANOMALIA)
        if n_erros or n_anom:
            if not messagebox.askyesno(
                    'Revisao pendente',
                    'A tabela tem {} erro(s) e {} anomalia(s) sem correcao.\n\n'
                    'O Inter pode recusar a importacao ou pagar a pessoa '
                    'errada.\n\nGerar a planilha assim mesmo?'.format(
                        n_erros, n_anom),
                    parent=self, icon='warning'):
                return

        caminho = filedialog.asksaveasfilename(
            parent=self, title='Salvar planilha do Inter',
            defaultextension='.xlsx',
            initialfile=nome_arquivo_padrao(),
            filetypes=[('Planilha do Excel', '*.xlsx')])
        if not caminho:
            return

        try:
            escrever_planilha(
                caminho, self.linhas,
                valor_como_texto=bool(self.var_valor_texto.get()),
                correcoes=self.correcoes,
                incluir_aba_correcoes=bool(self.var_aba_correcoes.get()),
                alertas_ignorados=len(self.alertas))
        except ErroPlanilha as exc:
            messagebox.showerror('Falha ao gerar', str(exc), parent=self)
            return
        except Exception as exc:
            messagebox.showerror(
                'Falha ao gerar',
                'Erro inesperado ao gravar:\n{}'.format(exc), parent=self)
            return

        qtd, total = V.resumo(self.linhas)
        n_avisos = sum(1 for a in self.alertas if a.nivel == V.NIVEL_AVISO)
        resumo = (
            'Planilha gerada:\n{}\n\n'
            'Linhas: {}\n'
            'Soma dos valores: R$ {}\n'
            'Alertas ignorados: {} ({} erro(s), {} anomalia(s), {} aviso(s))\n'
            'Correcoes automaticas registradas: {}\n'
            'Formato do valor: {}'.format(
                caminho, qtd, V.formata_valor_texto(total),
                len(self.alertas), n_erros, n_anom, n_avisos,
                len(self.correcoes),
                'texto' if self.var_valor_texto.get() else 'numero'))

        if messagebox.askyesno(APP_TITULO,
                               resumo + '\n\nAbrir a pasta do arquivo?',
                               parent=self):
            self._abrir_pasta(caminho)

    def configurar_empresa(self):
        dlg = DialogoConfigEmpresa(self)
        self.wait_window(dlg)

    def gerar_cnab240(self):
        if not self.linhas:
            messagebox.showwarning(
                APP_TITULO,
                'Nao ha nenhuma linha para gerar. Adicione favorecidos ou '
                'importe uma planilha.', parent=self)
            return

        cfg = C240.carregar_config()
        erros_cfg = C240.validar_config(cfg)
        if erros_cfg:
            if messagebox.askyesno(
                    'Dados da empresa incompletos',
                    'Para gerar o CNAB 240 e preciso configurar antes:\n\n- '
                    '{}\n\nAbrir a tela de configuracao agora?'.format(
                        '\n- '.join(erros_cfg)),
                    parent=self):
                self.configurar_empresa()
            return

        validas, invalidas = C240.separar_validas(self.linhas, self.alertas)
        if not validas:
            messagebox.showwarning(
                APP_TITULO,
                'Nenhuma linha esta valida para entrar no CNAB 240. Corrija '
                'os erros na aba Revisao e tente de novo.', parent=self)
            return

        if invalidas:
            numeros = ', '.join('#{}'.format(i) for i, _ in invalidas[:15])
            if len(invalidas) > 15:
                numeros += ', ...'
            if not messagebox.askyesno(
                    'Linhas com erro ficarao de fora',
                    '{} linha(s) com erro NAO vao entrar no arquivo: {}\n\n'
                    '{} linha(s) validas serao incluidas.\n\nContinuar?'
                    .format(len(invalidas), numeros, len(validas)),
                    parent=self, icon='warning'):
                return

        sequencial = int(cfg.get('sequencial_arquivo') or 1)
        nome_sugerido = C240.nome_arquivo(sequencial,
                                          cfg.get('codigo_convenio', '001'))

        caminho = filedialog.asksaveasfilename(
            parent=self, title='Salvar arquivo de remessa CNAB 240',
            defaultextension='.REM', initialfile=nome_sugerido,
            filetypes=[('Arquivo de remessa', '*.REM'),
                       ('Todos os arquivos', '*.*')])
        if not caminho:
            return

        pagamentos = [linha for _, linha in validas]
        try:
            conteudo, _, resumo = C240.gerar_remessa(pagamentos, cfg,
                                                      sequencial)
        except ValueError as exc:
            messagebox.showerror('Falha ao gerar', str(exc), parent=self)
            return
        except Exception as exc:
            log, _ = registrar_erro('gerar_cnab240')
            messagebox.showerror(
                'Falha ao gerar',
                'Erro inesperado ao montar o CNAB 240:\n{}\n\nDetalhes em:'
                '\n{}'.format(exc, log), parent=self)
            return

        try:
            with open(caminho, 'wb') as f:
                f.write(conteudo.encode('latin-1', errors='replace'))
        except PermissionError:
            messagebox.showerror(
                'Falha ao gerar',
                'Nao consegui salvar em:\n{}\n\nO arquivo pode estar aberto '
                'em outro programa. Feche-o e tente de novo.'.format(caminho),
                parent=self)
            return
        except Exception as exc:
            messagebox.showerror(
                'Falha ao gerar',
                'Erro inesperado ao gravar:\n{}'.format(exc), parent=self)
            return

        caminho_alertas = ''
        if invalidas:
            caminho_alertas = os.path.splitext(caminho)[0] + '_alertas.csv'
            try:
                C240.exportar_alertas(caminho_alertas, self.linhas,
                                      self.alertas)
            except Exception:
                registrar_erro('exportar_alertas do cnab240')
                caminho_alertas = ''

        cfg['sequencial_arquivo'] = sequencial + 1
        C240.salvar_config(cfg)

        resumo_msg = (
            'Arquivo de remessa gerado:\n{}\n\n'
            'Pagamentos incluidos: {}\n'
            'Valor total: R$ {}\n'
            'Linhas com erro deixadas de fora: {}'.format(
                caminho, resumo['quantidade'],
                V.formata_valor_texto(resumo['valor_total']),
                len(invalidas)))
        if caminho_alertas:
            resumo_msg += '\n\nMotivos das linhas de fora gravados em:\n{}'.format(
                caminho_alertas)

        if messagebox.askyesno(APP_TITULO,
                               resumo_msg + '\n\nAbrir a pasta do arquivo?',
                               parent=self):
            self._abrir_pasta(caminho)

    def enviar_selecionados(self):
        sel = self._selecionadas()
        if not sel:
            messagebox.showinfo(
                APP_TITULO,
                'Clique na tabela no pagamento que quer enviar. Use '
                'Ctrl+clique para marcar varios, ou Shift+clique para um '
                'intervalo.', parent=self)
            return
        self.enviar_via_api(somente=set(sel))

    def enviar_via_api(self, somente=None):
        """
        Envia os pagamentos validos direto pela API do Inter (POST /pix),
        um por um - sem gerar arquivo nem passar pelo portal. Isto move
        dinheiro de verdade (a nao ser que a conta exija aprovacao manual,
        caso em que cada pagamento fica pendente no Internet Banking).
        """
        if not self.linhas:
            messagebox.showwarning(
                APP_TITULO,
                'Nao ha nenhuma linha para enviar. Adicione favorecidos ou '
                'importe uma planilha.', parent=self)
            return

        try:
            cred = IAPI.carregar_credenciais()
        except IAPI.ErroInterAPI as exc:
            messagebox.showerror('Credenciais da API nao configuradas',
                                 str(exc), parent=self)
            return

        validas, invalidas = C240.separar_validas(self.linhas, self.alertas)
        if somente is not None:
            validas = [(i, l) for i, l in validas if i in somente]
            invalidas = [(i, l) for i, l in invalidas if i in somente]
        if not validas:
            messagebox.showwarning(
                APP_TITULO,
                'Nenhuma linha esta valida para enviar. Corrija os erros na '
                'aba Revisao e tente de novo.', parent=self)
            return

        if invalidas:
            numeros = ', '.join('#{}'.format(i) for i, _ in invalidas[:15])
            if len(invalidas) > 15:
                numeros += ', ...'
            if not messagebox.askyesno(
                    'Linhas com erro ficarao de fora',
                    '{} linha(s) com erro NAO serao enviadas: {}\n\n'
                    '{} linha(s) validas serao enviadas.\n\nContinuar?'
                    .format(len(invalidas), numeros, len(validas)),
                    parent=self, icon='warning'):
                return

        qtd, total = V.resumo([linha for _, linha in validas])
        resumo_msg = (
            'Isso vai enviar {} pagamento(s) Pix DE VERDADE, direto pela '
            'API do Inter ({}).\n\n'
            'Valor total: R$ {}\n\n'
            'Dependendo da configuracao da sua conta, cada pagamento pode '
            'ficar pendente de aprovacao manual no Internet Banking (Menu '
            'Superior > Aprovar > Gestao de Aprovacoes) em vez de ser '
            'efetivado na hora.\n\n'
            'Tem certeza que quer continuar?'
        ).format(qtd, cred['ambiente'].upper(), V.formata_valor_texto(total))

        if not messagebox.askyesno('Confirmar envio real', resumo_msg,
                                   parent=self, icon='warning'):
            return

        dlg = DialogoEnvioAPI(self, validas, cred)
        self.wait_window(dlg)

    def ver_historico_envios(self):
        dlg = DialogoHistoricoEnvios(self)
        self.wait_window(dlg)

    def salvar_modelo(self):
        caminho = filedialog.asksaveasfilename(
            parent=self, title='Salvar modelo em branco',
            defaultextension='.xlsx',
            initialfile='MODELO_PAGAMENTOS_INTER.xlsx',
            filetypes=[('Planilha do Excel', '*.xlsx')])
        if not caminho:
            return
        try:
            escrever_planilha(caminho, [], incluir_aba_correcoes=False)
        except ErroPlanilha as exc:
            messagebox.showerror('Falha ao gerar', str(exc), parent=self)
            return
        messagebox.showinfo(APP_TITULO, 'Modelo salvo em:\n{}'.format(caminho),
                            parent=self)

    def abrir_log(self):
        caminho = caminho_log()
        if not os.path.exists(caminho):
            messagebox.showinfo(APP_TITULO,
                                'Nenhum log ainda.\nEle seria criado em:\n{}'
                                .format(caminho), parent=self)
            return
        try:
            os.startfile(caminho)
        except Exception:
            messagebox.showinfo(APP_TITULO, 'Log em:\n{}'.format(caminho),
                                parent=self)

    def _abrir_pasta(self, caminho):
        try:
            if sys.platform.startswith('win'):
                os.startfile(os.path.dirname(os.path.abspath(caminho)))
            else:
                import subprocess
                subprocess.Popen(['xdg-open',
                                  os.path.dirname(os.path.abspath(caminho))])
        except Exception:
            pass

    # -- diversos ---------------------------------------------------------------#

    def mostrar_ajuda(self):
        messagebox.showinfo(
            'Como usar',
            '1. Adicione favorecidos a mao (+ Adicionar favorecido) e/ou\n'
            '   importe uma planilha bruta (.xlsx ou .csv).\n'
            '   Os dois modos alimentam a mesma tabela.\n\n'
            '2. Olhe a aba "Revisao": ela lista linha por linha o que esta\n'
            '   errado. Vermelho = erro, amarelo = anomalia (o caso classico\n'
            '   e telefone gravado no lugar do CPF), azul = aviso.\n'
            '   Nada disso bloqueia a geracao - voce decide.\n\n'
            '3. Duplo clique num alerta pula para a linha correspondente.\n'
            '   Duplo clique na linha abre a edicao.\n\n'
            '4. Escolha o formato do valor (numero ou texto) e clique em\n'
            '   "Gerar planilha".\n\n'
            'A planilha sai com a aba "Pagamentos" e os 8 cabecalhos exatos\n'
            'que o Inter espera. CPF/CNPJ vai como texto, preservando zero\n'
            'a esquerda.', parent=self)

    def _sair(self):
        if self.linhas and not messagebox.askyesno(
                APP_TITULO,
                'Ha {} linha(s) na tabela que ainda nao foram gravadas.\n'
                'Sair mesmo assim?'.format(len(self.linhas)), parent=self):
            return
        self.destroy()


def log_ambiente():
    """Primeira coisa gravada: se o processo morrer cedo, isso ja esta salvo."""
    log_evento('=' * 60)
    log_evento('app iniciado | python {} | {}'.format(
        sys.version.split()[0], sys.platform))
    # Carrega aqui de proposito: se a DLL do numpy/pandas abortar o processo
    # (acontece, e sem traceback), isso fica evidente ja na abertura em vez de
    # so na hora de importar a planilha. A linha "carregando" vem antes.
    for nome in ('openpyxl', 'pandas', 'numpy'):
        log_evento('  carregando {}...'.format(nome))
        try:
            mod = __import__(nome)
            log_evento('  {} {} ok'.format(
                nome, getattr(mod, '__version__', '?')))
        except Exception as exc:
            log_evento('  {} NAO CARREGOU: {}'.format(nome, exc))
    log_evento('  tk {}'.format(tk.TkVersion))


def autoteste(caminho):
    """
    Roda o pipeline de importacao sem abrir janela e escreve o resultado no log.

    Serve para conferir o .exe empacotado: sendo --windowed nao ha console para
    ver erro, e e justamente no bundle congelado que um import faltando aparece.
        GeradorPixInter.exe --autoteste "C:\\caminho\\planilha.xlsx"
    """
    log_evento('AUTOTESTE em {}'.format(caminho))
    try:
        colunas, registros = ler_arquivo_bruto(caminho)
        log_evento('AUTOTESTE lido: {} coluna(s), {} linha(s)'.format(
            len(colunas), len(registros)))
        mapa = sugerir_mapeamento(colunas)
        linhas, correcoes = aplicar_mapeamento(registros, mapa)
        alertas = V.validar_tudo(linhas)
        qtd, total = V.resumo(linhas)
        log_evento('AUTOTESTE convertido: {} linha(s), total R$ {}, {} '
                   'alerta(s), {} correcao(oes)'.format(
                       qtd, V.formata_valor_texto(total), len(alertas),
                       len(correcoes)))
        import tempfile
        saida = os.path.join(tempfile.gettempdir(), nome_arquivo_padrao())
        escrever_planilha(saida, linhas, correcoes=correcoes)
        log_evento('AUTOTESTE gravou: {} ({} bytes)'.format(
            saida, os.path.getsize(saida)))
        log_evento('AUTOTESTE OK')
        return 0
    except Exception:
        registrar_erro('AUTOTESTE falhou')
        log_evento('AUTOTESTE FALHOU - veja o traceback acima')
        return 1


def main():
    log_ambiente()

    if len(sys.argv) > 2 and sys.argv[1] == '--autoteste':
        # junta o resto: se quem chamou esqueceu as aspas, um caminho com
        # espacos chega picado em varios argv.
        raise SystemExit(autoteste(' '.join(sys.argv[2:]).strip('"')))

    ativar_dpi()

    def excecao_fatal(exc, val, tb):
        """Ultima linha de defesa: fora de callback, com .exe sem console."""
        caminho, texto = registrar_erro('erro fatal', (exc, val, tb))
        try:
            raiz = tk.Tk()
            raiz.withdraw()
            messagebox.showerror(
                'Erro fatal',
                'O aplicativo precisou fechar.\n\n{}\n\nO detalhe completo foi '
                'gravado em:\n{}\n\nEnvie esse arquivo para analise.'.format(
                    texto.strip().splitlines()[-1], caminho))
            raiz.destroy()
        except Exception:
            sys.stderr.write(texto)

    sys.excepthook = excecao_fatal

    try:
        AppPix().mainloop()
    except Exception:
        excecao_fatal(*sys.exc_info())
        raise SystemExit(1)


if __name__ == '__main__':
    main()
