
# Automatic PDF Document Generator | Gerador Automático de Documentos PDF

[English](#english) | [Português](#português)

---

# English

## About the Project

This project automates the generation of individual PDF documents using data from an Excel spreadsheet and a Microsoft Word (DOCX) template.

The application reads each row from `items.xlsx`, retrieves the corresponding information, replaces predefined placeholders in `template.docx`, and generates a customized PDF document for each record.

The original DOCX template is preserved, while temporary DOCX files are automatically deleted after PDF conversion.

## Features

- Read and process Excel spreadsheets.
- Automatically fill DOCX templates using predefined placeholders.
- Generate individual PDF documents for each spreadsheet record.
- Automatically convert DOCX files into PDF.
- Map categories, impact levels, and priorities to checkbox symbols.
- Format prices using two decimal places and a comma as the decimal separator.
- Insert the applicant's name and current date.
- Generate filenames based on item descriptions.
- Automatically remove temporary DOCX files.

## Technologies and Requirements

- Python 3.10 or later
- Microsoft Word (Windows or macOS)
- Pandas
- Python-docx
- OpenPyXL
- Docx2pdf

## Installation

Clone the repository:

```bash
git clone <repository-url>
cd <project-folder>
```

Create a virtual environment:

```bash
python -m venv .venv
```

Activate the virtual environment.

**Windows:**

```bash
.venv\Scripts\activate
```

**Linux/macOS:**

```bash
source .venv/bin/activate
```

Install the dependencies:

```bash
pip install pandas python-docx openpyxl docx2pdf
```

Alternatively, use the requirements file:

```bash
pip install -r system/requirements.txt
```

## Project Structure

```text
project/
│
├── system/
│   └── main.py
│
├── items.xlsx
├── template.docx
├── README.md
└── requirements.txt
```

## Usage

1. Fill in the `items.xlsx` spreadsheet with the required information.
2. Make sure `template.docx` contains all the required placeholders.
3. Run the application from the project's root directory:

```bash
python system/main.py
```

4. Enter the applicant's name when prompted.

The application will process every row in the spreadsheet and generate one customized PDF document per record.

## Spreadsheet Structure

The `items.xlsx` spreadsheet must contain the following columns:

| Column | Description |
|---|---|
| DESCRIPTION | Item description |
| CATEGORY | Item category |
| PRICE | Item price |
| UNIT | Unit of measurement |
| IMPACT | Impact level |
| PRIORITY | Priority level |

### Accepted CATEGORY Values

- `CATEGORY_A`
- `CATEGORY_B`
- `CATEGORY_C`
- `CATEGORY_D`

### Accepted IMPACT Values

- `HIGH IMPACT`
- `MEDIUM IMPACT`
- `LOW IMPACT`

### Accepted PRIORITY Values

- `HIGH`
- `MEDIUM`
- `LOW`

## Template Placeholders

The `template.docx` file must contain the following placeholders:

| Placeholder | Description |
|---|---|
| `((applicant))` | Applicant's name |
| `((description))` | Item description |
| `((price))` | Formatted item price |
| `((un))` | Unit of measurement |
| `((category))` | Item category |
| `((date))` | Current date |
| `((caa))` | Category A checkbox |
| `((cab))` | Category B checkbox |
| `((cad))` | Category D checkbox |
| `((hi))` | High impact checkbox |
| `((mi))` | Medium impact checkbox |
| `((li))` | Low impact checkbox |
| `((h))` | High priority checkbox |
| `((m))` | Medium priority checkbox |
| `((l))` | Low priority checkbox |

**Important:** Placeholders must remain intact within a single Word text segment (run). Avoid applying different formatting to parts of a placeholder, as Word may split it into multiple runs, preventing the application from replacing it.

## Checkbox Mapping

The application automatically selects the appropriate checkbox according to the values provided in the spreadsheet.

### Category

| Value | Category A | Category B | Category D |
|---|---|---|---|
| CATEGORY_A | ☒ | ☐ | ☐ |
| CATEGORY_B | ☐ | ☒ | ☐ |
| CATEGORY_C | ☐ | ☒ | ☐ |
| CATEGORY_D | ☐ | ☐ | ☒ |

### Impact

| Value | High | Medium | Low |
|---|---|---|---|
| HIGH IMPACT | ☒ | ☐ | ☐ |
| MEDIUM IMPACT | ☐ | ☒ | ☐ |
| LOW IMPACT | ☐ | ☐ | ☒ |

### Priority

| Value | High | Medium | Low |
|---|---|---|---|
| HIGH | ☒ | ☐ | ☐ |
| MEDIUM | ☐ | ☒ | ☐ |
| LOW | ☐ | ☐ | ☒ |

## Example Spreadsheet

| DESCRIPTION | CATEGORY | PRICE | UNIT | IMPACT | PRIORITY |
|---|---|---:|---|---|---|
| Laptop | CATEGORY_A | 3500.00 | UN | HIGH IMPACT | HIGH |
| Monitor | CATEGORY_B | 1200.00 | UN | MEDIUM IMPACT | MEDIUM |
| Mouse | CATEGORY_C | 80.00 | UN | LOW IMPACT | LOW |

## Output

For each row in the spreadsheet:

1. The application loads the original DOCX template.
2. The placeholders are replaced with the corresponding spreadsheet data.
3. The applicant's name and current date are inserted.
4. Category, impact, and priority checkboxes are selected.
5. A customized DOCX file is temporarily saved.
6. The DOCX file is converted into PDF.
7. The temporary DOCX file is deleted.

The final PDF files are saved in the directory from which the application is executed.

---

# Português

## Sobre o Projeto

Este projeto automatiza a geração de documentos PDF individuais utilizando informações de uma planilha Excel e um modelo de documento Microsoft Word (DOCX).

O sistema lê cada linha da planilha `items.xlsx`, obtém as informações correspondentes, substitui os marcadores predefinidos no arquivo `template.docx` e gera um documento PDF personalizado para cada registro.

O modelo DOCX original é preservado, enquanto os arquivos DOCX temporários são removidos automaticamente após a conversão para PDF.

## Funcionalidades

- Leitura e processamento de planilhas Excel.
- Preenchimento automático de modelos DOCX utilizando marcadores predefinidos.
- Geração de documentos PDF individuais para cada registro da planilha.
- Conversão automática de arquivos DOCX para PDF.
- Seleção automática de caixas de marcação conforme categoria, impacto e prioridade.
- Formatação de preços com duas casas decimais e vírgula como separador decimal.
- Inserção automática do nome do solicitante e da data atual.
- Geração de nomes de arquivos com base na descrição dos itens.
- Remoção automática dos arquivos DOCX temporários.

## Tecnologias e Requisitos

- Python 3.10 ou superior
- Microsoft Word (Windows ou macOS)
- Pandas
- Python-docx
- OpenPyXL
- Docx2pdf

## Instalação

Clone o repositório:

```bash
git clone <repository-url>
cd <project-folder>
```

Crie um ambiente virtual:

```bash
python -m venv .venv
```

Ative o ambiente virtual.

**Windows:**

```bash
.venv\Scripts\activate
```

**Linux/macOS:**

```bash
source .venv/bin/activate
```

Instale as dependências:

```bash
pip install pandas python-docx openpyxl docx2pdf
```

Ou utilize o arquivo de dependências:

```bash
pip install -r system/requirements.txt
```

## Estrutura do Projeto

```text
project/
│
├── system/
│   └── main.py
│
├── items.xlsx
├── template.docx
├── README.md
└── requirements.txt
```

## Como Utilizar

1. Preencha a planilha `items.xlsx` com as informações necessárias.
2. Certifique-se de que o arquivo `template.docx` contém todos os marcadores necessários.
3. Execute a aplicação a partir da raiz do projeto:

```bash
python system/main.py
```

4. Informe o nome do solicitante quando solicitado.

O sistema processará todas as linhas da planilha e gerará um documento PDF personalizado para cada registro.

## Estrutura da Planilha

A planilha `items.xlsx` deve conter as seguintes colunas:

| Coluna | Descrição |
|---|---|
| DESCRIPTION | Descrição do item |
| CATEGORY | Categoria do item |
| PRICE | Preço do item |
| UNIT | Unidade de medida |
| IMPACT | Nível de impacto |
| PRIORITY | Nível de prioridade |

### Valores Aceitos para CATEGORY

- `CATEGORY_A`
- `CATEGORY_B`
- `CATEGORY_C`
- `CATEGORY_D`

### Valores Aceitos para IMPACT

- `HIGH IMPACT`
- `MEDIUM IMPACT`
- `LOW IMPACT`

### Valores Aceitos para PRIORITY

- `HIGH`
- `MEDIUM`
- `LOW`

## Marcadores do Modelo

O arquivo `template.docx` deve conter os seguintes marcadores:

| Marcador | Descrição |
|---|---|
| `((applicant))` | Nome do solicitante |
| `((description))` | Descrição do item |
| `((price))` | Preço formatado do item |
| `((un))` | Unidade de medida |
| `((category))` | Categoria do item |
| `((date))` | Data atual |
| `((caa))` | Caixa de seleção da Categoria A |
| `((cab))` | Caixa de seleção da Categoria B |
| `((cad))` | Caixa de seleção da Categoria D |
| `((hi))` | Caixa de seleção de alto impacto |
| `((mi))` | Caixa de seleção de médio impacto |
| `((li))` | Caixa de seleção de baixo impacto |
| `((h))` | Caixa de seleção de alta prioridade |
| `((m))` | Caixa de seleção de média prioridade |
| `((l))` | Caixa de seleção de baixa prioridade |

**Importante:** Os marcadores devem permanecer inteiros em um único segmento de texto (run) do Word. Evite aplicar formatações diferentes em partes de um marcador, pois isso pode fazer com que o Word o divida em vários segmentos, impedindo sua substituição automática.

## Mapeamento das Caixas de Seleção

O sistema seleciona automaticamente a caixa correspondente conforme os valores informados na planilha.

### Categoria

| Valor | Categoria A | Categoria B | Categoria D |
|---|---|---|---|
| CATEGORY_A | ☒ | ☐ | ☐ |
| CATEGORY_B | ☐ | ☒ | ☐ |
| CATEGORY_C | ☐ | ☒ | ☐ |
| CATEGORY_D | ☐ | ☐ | ☒ |

### Impacto

| Valor | Alto | Médio | Baixo |
|---|---|---|---|
| HIGH IMPACT | ☒ | ☐ | ☐ |
| MEDIUM IMPACT | ☐ | ☒ | ☐ |
| LOW IMPACT | ☐ | ☐ | ☒ |

### Prioridade

| Valor | Alta | Média | Baixa |
|---|---|---|---|
| HIGH | ☒ | ☐ | ☐ |
| MEDIUM | ☐ | ☒ | ☐ |
| LOW | ☐ | ☐ | ☒ |

## Exemplo de Planilha

| DESCRIPTION | CATEGORY | PRICE | UNIT | IMPACT | PRIORITY |
|---|---|---:|---|---|---|
| Notebook | CATEGORY_A | 3500.00 | UN | HIGH IMPACT | HIGH |
| Monitor | CATEGORY_B | 1200.00 | UN | MEDIUM IMPACT | MEDIUM |
| Mouse | CATEGORY_C | 80.00 | UN | LOW IMPACT | LOW |

## Saída

Para cada linha da planilha:

1. A aplicação carrega o modelo DOCX original.
2. Os marcadores são substituídos pelos dados correspondentes da planilha.
3. O nome do solicitante e a data atual são inseridos.
4. As caixas de categoria, impacto e prioridade são selecionadas.
5. Um arquivo DOCX personalizado é salvo temporariamente.
6. O arquivo DOCX é convertido para PDF.
7. O arquivo DOCX temporário é removido.

Os arquivos PDF finais são salvos no diretório a partir do qual a aplicação foi executada.
