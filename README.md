# Extrator de Acórdãos: PDF para Excel

[![Testes](https://github.com/kaykechico/extrator-acordao/actions/workflows/tests.yml/badge.svg)](https://github.com/kaykechico/extrator-acordao/actions/workflows/tests.yml)

Extrai o texto de acórdãos em PDF e consolida os dados em uma planilha Excel, com uma linha por arquivo: número do processo (CNJ), processos citados e texto integral.

## Requisitos

- Python 3.11 ou superior
- Dependências do projeto:

  ```powershell
  pip install -r requirements.txt
  ```

- Opcional: [Tesseract](https://github.com/UB-Mannheim/tesseract/wiki) com o idioma português, para ler PDFs escaneados

## Uso

1. Coloque os PDFs na pasta `pdfs`, ao lado do script. Subpastas são incluídas. Se a pasta não existir, ela é criada na primeira execução.
2. Execute o script:
   - Windows: duplo clique em `pdf_to_excel.pyw`
   - Linux: `python3 pdf_to_excel.pyw`
3. O resultado é gravado em `processos_extraidos.xlsx`, na mesma pasta do script.

O script não tem opções de linha de comando. Se receber algum argumento, exibe um aviso e encerra sem processar.

## Planilha gerada

| Coluna | Conteúdo |
|---|---|
| Título do Arquivo | Nome do PDF, com a subpasta quando houver |
| Número do Processo | CNJ do nome do arquivo ou, na falta dele, o primeiro CNJ válido do texto |
| Outros Processos | Demais números CNJ citados no texto |
| Status | Sucesso, Criptografado, Sem texto ou Erro |
| Detalhes | Motivo do erro ou aviso, como arquivo vazio, arquivo que não é PDF, PDF danificado ou páginas escaneadas sem leitura |
| Conteúdo | Texto integral do acórdão |

Todo número CNJ é validado pelo dígito verificador. Textos com mais de 32.767 caracteres, o limite de uma célula do Excel, continuam nas colunas `Conteúdo (2)`, `Conteúdo (3)` e seguintes. Todas as linhas são mantidas, inclusive as de processos repetidos.

## Comportamento automático

- **OCR:** ativado quando o Tesseract com o idioma português está na pasta padrão de instalação, no PATH ou na pasta indicada em `TESSDATA_PREFIX`. Sem ele, PDFs compostos só por páginas escaneadas recebem o status Sem texto, e o log indica a instalação do Tesseract. Em PDFs que misturam texto e páginas escaneadas, o texto lido é mantido e a coluna Detalhes informa quantas páginas ficaram sem leitura.
- **PDFs com senha:** recebem o status Criptografado. Para processá-los, salve uma cópia sem senha na pasta.
- **Links:** um arquivo acessível por link simbólico ou junção é lido uma única vez.
- **Paralelismo:** a quantidade de processos depende do número e do tamanho dos PDFs. Cada PDF é lido em um processo isolado, de modo que um arquivo que derrube o leitor gera Erro apenas na própria linha.

## Execução

| Situação | Resultado | Código de saída |
|---|---|---|
| Planilha gerada | `processos_extraidos.xlsx` atualizado | `0` |
| Nenhum PDF encontrado | Planilha anterior preservada | `1` |
| Planilha aberta no Excel ao iniciar | Aviso e encerramento antes do processamento | `1` |
| Planilha aberta no Excel durante a execução | Dados salvos em um arquivo com data e hora no nome | `1` |
| Falha na gravação | Mensagem de erro no log | `1` |

Em tarefas agendadas, execute com `python.exe pdf_to_excel.pyw`. No duplo clique, a janela aguarda uma tecla ou fecha após 60 segundos.

## Testes

```powershell
pip install -r requirements.txt pytest
python -m pytest tests
```

## Licença

O código deste repositório é distribuído sob a licença MIT. A leitura de PDF usa o [PyMuPDF](https://pymupdf.readthedocs.io/), licenciado sob AGPL-3.0 ou licença comercial da Artifex. Quem distribuir a ferramenta ou oferecê-la como serviço também deve cumprir os termos da AGPL.
