# Leitor de PDFs de pendências

Este script lê os PDFs da pasta do projeto e gera uma planilha Excel com os dados encontrados.

## Dados extraídos

A planilha contém uma linha por item e as seguintes colunas:

- Item
- Quantidade
- Código do item
- Nome do paciente
- Movimento
- Data da pendência
- Arquivo PDF de origem

Os campos do paciente, movimento e data são repetidos para cada item encontrado no mesmo documento.

## Requisitos

- Python 3.10 ou superior
- As bibliotecas listadas em `requirements.txt`

## Instalação e execução no Windows

Abra o PowerShell e execute:

```powershell
cd "C:\Users\BRUNO\OneDrive\Documentos\Desktop\documento de pendencia"
python -m pip install -r ".\Codigo\requirements.txt"
python ".\Codigo\analise.py"
```

O script procura arquivos `.pdf` na pasta do projeto e em suas subpastas. A pasta de entrada é determinada pela localização do próprio script, portanto ele pode ser executado de outro diretório.

## Arquivo gerado

O resultado é salvo na pasta do projeto como `relatorio_pendencias.xlsx`, na aba `Pendências`. A planilha inclui filtro, cabeçalho fixo e uma coluna para identificar o PDF de origem.

Ao executar novamente, o arquivo de resultado é substituído. Feche-o no Excel antes de executar o script outra vez.

## Observações

- O script extrai texto selecionável do PDF; documentos que contenham apenas páginas digitalizadas como imagem podem não fornecer os dados corretamente.
- Ao final, o terminal informa quantos PDFs foram processados, quantos itens foram registrados e quantos registros têm campos não identificados.
- Se ocorrer um erro de leitura, confira se o PDF abre normalmente e se as dependências foram instaladas pelo comando acima.
