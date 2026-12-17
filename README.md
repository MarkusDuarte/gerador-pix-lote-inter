# Gerador de Pix em lote — Banco Inter Empresas

App desktop (Tkinter) para pagamentos Pix em lote pelo Banco Inter Empresas.
A partir de uma tabela de favorecidos (digitada ou importada de planilha), o
app valida cada linha e oferece três saídas:

1. **Planilha `.xlsx`** no formato de importação de Pix em lote do Inter;
2. **Arquivo de remessa CNAB 240 (`.REM`)**, layout Pix (forma de lançamento "45");
3. **Envio direto pela API do Inter**, sem arquivo.

## Requisitos e instalação

Python 3.8+ no Windows (Tkinter já vem com o Python oficial).

```bash
pip install -r requirements.txt
```

Dependências: `openpyxl` (escrita da planilha), `pandas` (leitura da planilha
bruta) e `requests` (API do Inter).

## Rodar

Prefira o **`rodar.bat`** (duplo clique). Ele abre o app em processo próprio,
sem console e **solto do terminal** — fechar ou interromper o terminal não
derruba mais a janela. Rodar `python app_pix.py` direto amarra a vida do app
àquele terminal.

```bash
rodar.bat
```

## Configuração

Há dois tipos de dado de configuração, e **nenhum dos dois é versionado**:

- **Dados da empresa pagadora** (CNPJ, conta, endereço, sequencial da remessa
  CNAB 240): ficam em `config_empresa.json`, ao lado do app. Copie
  `config_empresa.example.json` para `config_empresa.json` e edite, ou
  preencha pela tela **CNAB 240 → Configurar dados da empresa...**. O app
  atualiza o `sequencial_arquivo` sozinho a cada remessa gerada.
- **Credenciais da API do Inter** (client_id, client_secret, certificado e
  chave privada): ficam em `%APPDATA%\GeradorPixInter\inter_api\`, fora da
  pasta do projeto. Veja a seção "Configurar a credencial" abaixo.

## Arquivos

| Arquivo | O que faz |
|---|---|
| `validacoes.py` | Funções puras: CPF/CNPJ, telefone, e-mail, UUID, valor, data, normalização e regras de alerta. Não importa Tkinter. |
| `planilha.py` | Leitura da planilha bruta (pandas), mapeamento de colunas e escrita do .xlsx final (openpyxl). |
| `cnab240_pix.py` | Gerador do arquivo de remessa CNAB 240 — Pix em lote (.REM), byte a byte. Funções puras, não importa Tkinter. |
| `inter_api.py` | Cliente da API do Inter Empresas (OAuth2 + mTLS) — envia Pix direto, sem gerar arquivo. Funções puras, não importa Tkinter. |
| `app_pix.py` | Interface Tkinter (janela principal + diálogo de favorecido + diálogo de mapeamento + diálogo de dados da empresa + diálogo de envio via API + diálogo de histórico). |
| `test_validacoes.py` | 33 testes das funções puras de validação. `python test_validacoes.py` |
| `test_cnab240_pix.py` | 22 testes do gerador de CNAB 240 (tamanho de registro, posição de campos, filtro de linhas inválidas). `python test_cnab240_pix.py` |
| `test_inter_api.py` | 16 testes das partes puras do cliente da API (montagem do payload, dedução da chave Pix, classificação de erro, log). Não faz nenhuma chamada de rede. `python test_inter_api.py` |
| `teste_envio_real.py` | Script manual para testar o envio de UM pagamento real de valor baixo, fora do app. Pergunta a chave de destino e só envia após confirmação digitada. |
| `config_empresa.example.json` | Modelo (dados fictícios) do `config_empresa.json`, que guarda os dados fixos do pagador para o CNAB 240. |
| `build_exe.bat` | Empacota com PyInstaller (`--onedir --windowed` por padrão). |

Gerados em tempo de execução e **não versionados**: `config_empresa.json`,
`log_envios_pix.jsonl` (histórico de envios via API, visível em "Pix via API →
Ver histórico de envios...") e `pix_lote_erros.log`.

## Gerar o arquivo de remessa CNAB 240 (.REM) para o Inter

Além da planilha de importação (acima), o app monta diretamente o **arquivo
de remessa CNAB 240**, no layout Pix em lote (forma de lançamento "45") do
Banco Inter — pronto para envio ao banco, sem passar pelo portal.

1. **CNAB 240 → Configurar dados da empresa...** (uma vez só): CNPJ, conta,
   endereço e o número sequencial do próximo arquivo. Ficam salvos em
   `config_empresa.json`, ao lado do `.py`/`.exe`. (A agência mantenedora não
   entra aqui — é sempre `"00001"`, fixa pelo Inter, independente da agência
   real do cliente; ver nota abaixo.)
2. Monte a tabela normalmente (Modo A ou B) e confira a aba **Revisão**.
3. **CNAB 240 → Gerar arquivo de remessa (.REM)...** (ou `Ctrl+R`). Linhas
   com **erro** (CPF/CNPJ inválido, campo obrigatório vazio, valor
   zero/negativo, data inválida, chave incoerente com o tipo) ficam de fora
   automaticamente — o app avisa quantas e quais antes de gerar, e grava o
   motivo de cada uma em um `..._alertas.csv` ao lado do `.REM`. Aviso e
   anomalia sem erro associado não bloqueiam.
4. O sequencial do arquivo é incrementado sozinho a cada geração bem-sucedida
   (nome no padrão `CI240_001_NNNNNNN.REM`).

O layout foi conferido campo a campo contra o **"Manual CNAB 240 -
Pagamentos" (V1.21) baixado do próprio Internet Banking PJ do Inter**, não é
mais só a transcrição inicial. Isso corrigiu, entre outras coisas: o
Segmento A não trazia o nome nem o CPF/CNPJ do favorecido (o manual exige os
dois), e havia um campo `"00010"` no Segmento A que não existe no manual
real. Duas notas que sobreviveram a essa conferência (documentadas também no
topo de `cnab240_pix.py`):

- **Tipo de serviço** (posição 10-11 do Header de Lote): `"20"` (Pagamento a
  Fornecedor) e `"98"` (Diversos) são ambos códigos válidos pela Nota 02 do
  manual — não há uma resposta única certa, é uma escolha sua. Ajustável em
  "Configurar dados da empresa...".
- **Número sequencial do arquivo**: o próprio manual se contradiz — a seção
  do nome de arquivo diz posição 111-117 (7 dígitos), mas a tabela detalhada
  do Header de Arquivo diz 158-163 (6 dígitos). Seguimos a tabela detalhada
  por ser mais específica; o nome do arquivo grava os mesmos dígitos em 7
  posições (`CI240_001_NNNNNNN.REM`).

Todos os outros campos (Header de Arquivo, Header de Lote, Segmento A,
Segmento B, Trailers) seguem as posições do manual real, com cada registro
conferido byte a byte no momento da geração — um campo fora de posição ou
tamanho levanta erro em vez de gerar um arquivo desalinhado.

## Enviar Pix direto pela API do Inter (sem arquivo, sem portal)

Alternativa ao CNAB 240: o app manda cada pagamento válido direto pela
**API do Inter Empresas** (`POST /banking/v2/pix`), um por um — sem gerar
`.REM`, sem passar pelo validador do portal. A resposta vem estruturada na
hora (sucesso, erro específico, ou "aguardando aprovação").

### Configurar a credencial (uma vez só)

O client_id/client_secret/certificado ficam em
`%APPDATA%\GeradorPixInter\inter_api\`, **fora da pasta do projeto** — não
vão junto se você copiar a pasta, versionar o código ou empacotar o `.exe`.
Nunca coloque esses arquivos dentro do repositório.

1. No Internet Banking PJ → **Soluções para sua empresa → Nova Integração**.
2. Marque **"Pagamentos"** e depois, em **Configurações Avançadas → API
   Banking → Pagamentos**, marque especificamente **"Realizar pagamentos
   Pix"** (e "Consultar pagamentos Pix", opcional). Não é a caixa "Pix" da
   tela inicial — aquela é só para *receber* (Pix Cobrança).
3. Baixe o zip com certificado/chave. Rode no seu PowerShell:

   ```powershell
   $dest = Join-Path $env:APPDATA "GeradorPixInter\inter_api"
   New-Item -ItemType Directory -Force -Path $dest | Out-Null

   $zip = "CAMINHO\DO\Inter_API-Chave_e_Certificado.zip"
   Expand-Archive -Path $zip -DestinationPath $dest -Force
   Move-Item (Join-Path $dest "Inter API_Certificado.crt") (Join-Path $dest "certificado.crt") -Force
   Move-Item (Join-Path $dest "Inter API_Chave.key") (Join-Path $dest "chave.key") -Force

   $clientId = Read-Host "Cole o clientId"
   $clientSecret = Read-Host "Cole o clientSecret"
   @{
       client_id = $clientId; client_secret = $clientSecret
       ambiente = "producao"; conta_corrente = ""
       certificado = "certificado.crt"; chave = "chave.key"
   } | ConvertTo-Json | Set-Content (Join-Path $dest "credenciais.json") -Encoding utf8
   ```

4. Teste a conexão (só leitura, não move dinheiro):
   ```bash
   python -c "import inter_api as I; print(I.consultar_saldo(I.carregar_credenciais()))"
   ```

### Testar o envio de verdade

`teste_envio_real.py` manda **um** pagamento de valor baixo, pede
confirmação digitada, e usa o mesmo caminho de código da integração
definitiva. Rode-o você mesmo antes de confiar no envio em lote:

```bash
python teste_envio_real.py
```

### Usar no app

Para enviar só alguns pagamentos, clique neles na tabela (`Ctrl+clique` marca
vários, `Shift+clique` um intervalo) e use **Enviar selecionados** no rodapé.

**Pix via API → Enviar pagamentos via API do Inter...** (ou `Ctrl+E`). Mesmo
filtro de linhas válidas do CNAB 240 (linhas com erro ficam de fora), com uma
tela de confirmação mostrando quantidade e valor total antes de enviar. O
envio roda em segundo plano (1 chamada/segundo, limite da API) com o
resultado de cada linha aparecendo em tempo real; dá para exportar um CSV de
auditoria no final.

Se a sua conta exigir aprovação manual (Menu Superior → Aprovar → Gestão de
Aprovações no Internet Banking), cada pagamento enviado fica pendente lá até
você aprovar — nada é debitado antes disso.

### Histórico de envios e chaves não cadastradas

Todo envio (pelo app ou pelo `teste_envio_real.py`) é gravado em
`log_envios_pix.jsonl`, ao lado do `.py`/`.exe` — só nome, chave, valor e
resultado, nunca credencial. **Pix via API → Ver histórico de envios...**
mostra esse histórico numa tabela, com uma checkbox para filtrar só
problemas.

Erros são classificados automaticamente: quando a mensagem do banco indica
que a **chave Pix não está cadastrada/não foi encontrada** (o caso mais
comum quando um favorecido ainda não ativou a chave no banco dele), a linha
aparece destacada como "CHAVE NAO CADASTRADA" em vez de um "ERRO" genérico
— tanto na tela de envio em tempo real quanto no histórico.

## Formato de saída

Aba única **`Pagamentos`**, cabeçalhos na linha 1, exatamente nesta ordem e
sem acentos:

1. `Nome do favorecido (obrigatorio)`
2. `Tipo de chave Pix` — só `telefone`, `email`, `cpf_cnpj`, `aleatoria`
3. `Chave Pix`
4. `Tipo doc favorecido` — só `CPF` ou `CNPJ`
5. `CPF/CNPJ do favorecido (so numeros)` — **texto** (`number_format '@'`), zero à esquerda preservado
6. `Valor (R$)` — número com 2 casas (padrão) ou texto `"150,00"`, escolhido no rodapé
7. `Data pagamento (DD/MM/AAAA)` — texto
8. `Seu numero (opcional)` — texto, `;` e espaços removidos

O arquivo sai como `PAGAMENTOS_INTER_CONSOLIDADO_DD-MM-AAAA.xlsx` (data do dia)
e, se marcado, com uma segunda aba **`Correcoes`** listando tudo que o app
normalizou sozinho.

## Os dois modos de entrada

**Modo A — digitação.** `+ Adicionar favorecido` abre um formulário com
validação em tempo real: cada campo mostra logo abaixo o que está errado
enquanto você digita. `Salvar e adicionar outro` mantém o fluxo. Duplo clique
numa linha da tabela abre a edição.

**Modo B — importar.** `Importar planilha bruta...` aceita `.xlsx`, `.xls`,
`.csv` e `.txt`. O app tenta casar as colunas sozinho pelo cabeçalho; se algum
campo obrigatório ficar sem origem, abre a tela de mapeamento — com prévia das
5 primeiras linhas, uma data padrão e a opção de **deduzir** `Tipo doc` (pelo
tamanho do documento) e `Tipo de chave Pix` (pelo formato da chave).

Os dois modos alimentam a **mesma tabela**. Coluna faltando não derruba o app:
o campo fica vazio e aparece na revisão.

## Painel de revisão

Lista **todos** os problemas antes de gerar, linha a linha e campo a campo.
Nada bloqueia a geração — o app avisa, você decide.

- 🔴 **ERRO** — CPF/CNPJ com dígito verificador inválido, chave incoerente com
  o tipo, campo obrigatório vazio, valor zero/negativo/com mais de 2 casas,
  data inválida.
- 🟡 **ANOMALIA** — *telefone gravado no lugar do CPF*: 11 dígitos, começa com
  DDD válido e o DV de CPF não fecha. É o erro mais silencioso e por isso ele
  domina a cor da linha, mesmo havendo erros junto.
- 🔵 **aviso** — data no passado, data que será reformatada, chave Pix
  repetida (pagamento duplicado?), nome muito curto.

Divergência entre uma chave de telefone/e-mail e o CPF do favorecido **é
normal** e não gera alerta. Só o tipo `cpf_cnpj` exige chave igual ao documento.

Duplo clique num alerta salta para a linha correspondente na tabela.

## Quando algo dá errado

Todo erro não previsto é gravado em **`pix_lote_erros.log`**, na mesma pasta do
`app_pix.py` (ou do `.exe`); se a pasta for somente leitura, vai para o `%TEMP%`.
O app mostra o caminho do log na mensagem de erro e **mantém a janela aberta com
a tabela intacta** — erro em callback não fecha o programa. Se ele fechar mesmo
assim, o traceback fica no log pelo `sys.excepthook`. `Ajuda > Abrir log de
erros` abre o arquivo.

O log também grava uma **trilha de execução** (versões carregadas, cada passo da
importação), liberada em disco a cada linha. Isso existe para o caso em que o
processo morre sem traceback — crash nativo, DLL do numpy abortando, ou o
terminal levando o app junto: a última linha do log diz onde parou.

Se o seletor de arquivos do Windows falhar, use
`Arquivo > Importar por caminho (digitado)...`.

## Empacotar como .exe

```bash
build_exe.bat
```

Gera `dist\GeradorPixInter\GeradorPixInter.exe` — **sem janela de console**.
Distribua a pasta inteira, não só o `.exe`.

O build usa `--onedir` de propósito, não `--onefile`. O `--onefile` se
descompacta sozinho num diretório temporário a cada execução — exatamente o que
um packer de malware faz — e é o que mais dispara heurística de antivírus. Ele
também abre bem mais devagar. Se quiser mesmo o arquivo único:

```bash
build_exe.bat onefile
```

Para conferir que o executável empacotado realmente funciona (ele é
`--windowed`, então não há console para ver erro), rode o autoteste: ele
importa uma planilha, valida, gera o .xlsx e escreve o resultado no log.

```bash
dist\GeradorPixInter\GeradorPixInter.exe --autoteste "C:\caminho\planilha.xlsx"
```

## Levar para outra máquina

A pasta `--onedir` tem **2573 arquivos**. Copiar isso solto por rede, pendrive
ou nuvem é onde a cópia falha pela metade — e o sintoma é justamente
`ModuleNotFoundError: No module named 'openpyxl'`, porque o executável arranca
mas não acha o resto. **Nunca copie a pasta arquivo por arquivo.**

Há duas formas seguras de transferir o resultado do build:

| Forma | Quando usar |
|---|---|
| Zip da pasta `dist\GeradorPixInter\` | Extraia o zip na outra máquina. Menos sujeito a antivírus. **Extraia antes de rodar** — não execute de dentro do zip. |
| `.exe` único (`build_exe.bat onefile`) | Um arquivo só, impossível de copiar pela metade. Mais prático para transferir, com mais chance de aviso de antivírus e abertura mais lenta. |

Os binários não são versionados no repositório (ficam fora pelo `.gitignore`);
gere-os com `build_exe.bat`. Para conferir a integridade depois de copiar,
compare o hash dos dois lados:

```bash
Get-FileHash GeradorPixInter_arquivo_unico.exe -Algorithm SHA256
```

Se o hash não bater, a cópia veio corrompida — copie de novo. E para confirmar
que funciona lá sem depender da interface, rode o autoteste e leia o
`pix_lote_erros.log` que aparece ao lado do executável.

As credenciais da API ficam em `%APPDATA%` de cada máquina e **não** vão no
build: configure-as na máquina de destino.

O build também usa `--collect-all openpyxl`, que extrai o openpyxl como pasta
real em `_internal` em vez de deixá-lo só dentro do arquivo compactado embutido
no `.exe` — assim a falta dele é visível numa inspeção da pasta.

## Aviso do Windows no executável

O que o build já faz para reduzir o atrito, tudo verificado neste projeto:

- `--onedir` em vez de `--onefile` (o maior fator isolado);
- `--noupx` — compactação UPX é gatilho clássico de antivírus;
- metadados de versão embutidos (`versao.txt`) — binário anônimo é mais suspeito;
- ícone próprio (`icone.ico`);
- módulos não usados excluídos, reduzindo o número de DLLs nativas.

Com isso, uma varredura do Windows Defender na pasta do build não acusou nada.

**Mas isso não elimina o SmartScreen.** São duas coisas diferentes:

| | O que é | Como resolve |
|---|---|---|
| **Defender (antivírus)** | Detecção de malware por assinatura/heurística | As medidas acima. Se houver falso positivo, envie o arquivo em [microsoft.com/wdsi/filesubmission](https://www.microsoft.com/en-us/wdsi/filesubmission) |
| **SmartScreen** | "O Windows protegeu o computador" ao abrir um `.exe` **sem reputação** | Só some com **assinatura digital** de certificado confiável, ou com o tempo/volume de downloads |

Um `.exe` novo e não assinado não tem reputação nenhuma — o SmartScreen pode
avisar mesmo com o antivírus totalmente satisfeito. Não há truque de build que
resolva isso; quem promete o contrário está errado. Opções reais:

1. **Só clicar em "Mais informações" → "Executar assim mesmo"**, na primeira vez.
   Para uso na sua própria máquina, é o caminho normal e o aviso não volta.
2. **Certificado de assinatura de código** (~US$ 200–400/ano; o tipo EV zera o
   SmartScreen na hora). É a única solução definitiva, e vale se você for
   distribuir o app para outras pessoas.
3. **Certificado autoassinado** instalado em "Editores Confiáveis" da máquina:
   resolve **localmente**, nas máquinas onde você instalar o certificado. Não
   serve para distribuição ampla.

Adicionar uma exclusão do Defender para a pasta do build também funciona, mas
é mexer numa configuração de segurança da máquina — faça você mesmo, ciente de
que aquela pasta deixa de ser verificada.

## Testes

```bash
python test_validacoes.py
python test_cnab240_pix.py
python test_inter_api.py
```

Nenhum CPF/CNPJ real está embutido no código ou nos testes — os documentos dos
testes foram gerados só para bater o dígito verificador. Nenhum dos testes faz
chamada de rede.

## Licença

Distribuído sob a licença MIT. Veja o arquivo [LICENSE](LICENSE).

Este projeto não tem vínculo com o Banco Inter; usa apenas a documentação
pública e a API que o banco disponibiliza a seus clientes PJ.
