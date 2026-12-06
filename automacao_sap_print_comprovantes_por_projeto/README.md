# Automação RPA SAP FBL1N com Python

Projeto demonstrativo de portfólio que utiliza **Python e SAP GUI Scripting** para automatizar consultas na transação FBL1N, processar documentos de uma planilha Excel e organizar evidências por projeto.

> **Nota:** versão educacional com dados fictícios. Os identificadores de tela do SAP podem variar conforme o ambiente. A automação não foi validada em uma sessão SAP real.

## Funcionalidades

- Lê documentos e projetos de uma planilha Excel.
- Remove combinações duplicadas de documento e projeto.
- Conecta-se a uma sessão SAP GUI já aberta.
- Consulta a transação **FBL1N** e procura o documento de compensação.
- Captura imagens da listagem e organiza os arquivos em pastas por projeto.
- Registra erros de processamento sem interromper os demais documentos.

## Tecnologias utilizadas

- **Python 3.10+**
- **SAP GUI Scripting** e `pywin32` para automação da interface SAP no Windows
- **openpyxl** para leitura do Excel
- **Pillow** para composição das capturas

## Estrutura do projeto

```text
python-sap-fbl1n-rpa/
├── exemplo/
│   └── documentos_exemplo.xlsx
├── src/
│   └── automacao_sap.py
├── .env.example
├── .gitignore
├── requirements.txt
└── README.md
```

## Pré-requisitos

- Windows com Python 3.10 ou superior.
- SAP GUI instalado, com sessão autenticada e SAP GUI Scripting habilitado e autorizado.
- Permissão para consultar os documentos no ambiente SAP utilizado.

## Instalação

Abra o PowerShell na pasta do projeto e execute:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Configuração e execução

Configure as variáveis de ambiente na sessão atual do PowerShell, substituindo os valores ilustrativos pelos códigos autorizados:

```powershell
$env:SAP_FORNECEDOR = "CODIGO_AUTORIZADO"
$env:SAP_EMPRESA = "EMPRESA_AUTORIZADA"
$env:SAP_LIMITE_TESTE = "1"

python src/automacao_sap.py
```

Opcionalmente, informe os caminhos de entrada e saída:

```powershell
$env:SAP_CAMINHO_EXCEL = "C:\dados_locais\documentos.xlsx"
$env:SAP_PASTA_BASE = "C:\dados_locais\saida"
```

> O arquivo `.env.example` é apenas um modelo de referência. O script **não carrega** um arquivo `.env` automaticamente.

## Formato da planilha

A planilha de exemplo é inteiramente fictícia e usa a aba `Planilha1`. O script lê os dados a partir da linha 2:

| Coluna | Campo | Uso |
|---|---|---|
| A a D | Informações demonstrativas | Ignoradas pelo script |
| E | Documento | Identificador consultado |
| F | Projeto | Nome da pasta de saída |

Para preservar zeros à esquerda, mantenha os identificadores dos documentos como **texto** no Excel. A aba pode ser alterada com a variável `SAP_NOME_ABA`.

## Funcionamento

1. Lê a planilha e elimina pares repetidos de documento e projeto.
2. Conecta-se à sessão SAP GUI já aberta.
3. Acessa a transação `/nFBL1N`.
4. Aplica os filtros e busca o documento de compensação.
5. Captura a listagem e salva a evidência em `saida/<projeto>/<documento>.png`.

## Limitações e segurança

- A execução depende do layout SAP, das permissões e dos identificadores dos controles da interface.
- As capturas podem conter sobreposição entre trechos da listagem.
- A captura da tela inteira como alternativa foi desativada para reduzir o risco de registrar outras janelas.
- Não inclua no GitHub credenciais, dados de fornecedores, planilhas reais, capturas operacionais ou caminhos internos.
- O `.gitignore` ajuda a evitar inclusões acidentais, mas não remove arquivos já registrados no histórico Git.
- Antes de publicar ou reutilizar código derivado de uma automação corporativa, confirme a autorização e os direitos de publicação aplicáveis.

## Verificação básica

Para conferir a sintaxe do código sem acessar o SAP:

```powershell
python -m compileall -q src
```

Essa verificação não substitui testes em ambiente SAP autorizado.

## Licença

Nenhuma licença de reutilização é concedida por este exemplo. Inclua uma licença somente após confirmar que você possui os direitos necessários para publicar e licenciar o código.
