# Spreadsheet Scraper and Consolidator

Aplicação local em Python/Flask para descobrir arquivos Excel, extrair avaliações tabulares, consolidar os registros em SQLite e Excel e gerar certificados a partir de um modelo PowerPoint.

O repositório contém apenas código reutilizável. Arquivos de entrada, bancos, relatórios e apresentações reais não fazem parte do projeto compartilhável.

## Requisitos

- Python 3.10+
- `flask`
- `pandas`
- `openpyxl`
- `python-pptx` (somente para geração de certificados)

Instale as dependências no ambiente virtual de sua preferência:

```powershell
python -m pip install flask pandas openpyxl python-pptx
```

## Configuração

Defina `SCRAPER_DATA_DIR` para a pasta que contém os arquivos de entrada. Sem essa variável, a aplicação usa `data\` ao lado do código.

```powershell
$env:SCRAPER_DATA_DIR = "C:\caminho\para\seus\dados"
```

## Uso

Inicie a interface web:

```powershell
python app.py
```

Depois abra `http://localhost:5000`. A interface permite escanear uma pasta, consolidar planilhas e consultar o SQLite gerado.

Para consolidar pela linha de comando:

```powershell
python -c "from consolidate import consolidate_directory; consolidate_directory(r'.\data')"
```

The parser uses generic fields (`Entity`, `Reviewer`, `Cycle`, `Question`, and
`Score`). Input labels and score-column positions can be customized through
`ParserConfig` or the command-line options exposed by the scripts.

Para criar uma base de níveis a partir de um workbook compatível:

```powershell
python build_niveis_db.py --input .\data\levels.xlsx --sheet Levels
```

Para gerar certificados, forneça um modelo com o placeholder configurado e uma planilha com uma coluna de nomes:

```powershell
python gerar_certificados.py `
  --template .\data\certificate_template.pptx `
  --names .\data\names.xlsx `
  --name-column Names `
  --output .\data\certificates_generated.pptx `
  --placeholder "RECIPIENT NAME"
```

## Estrutura

- `app.py`: servidor Flask e API.
- `consolidate.py`: descoberta e consolidação de avaliações.
- `build_niveis_db.py`: conversão configurável de uma planilha de níveis para SQLite/Excel.
- `gerar_certificados.py`: preenchimento de nomes em um modelo PPTX.
- `templates/` e `static/`: interface web.

Dados de negócio, caminhos locais, credenciais e relatórios devem permanecer fora do controle de versão. O `.gitignore` cobre arquivos temporários e saídas comuns; personalize-o para os formatos de dados usados localmente.
