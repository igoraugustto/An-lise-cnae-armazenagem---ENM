# Analise CNAE Armazenagem - ENM

Script em Python para ler notas fiscais em PDF, validar codigo/descricao de servico e gerar uma planilha Excel de conferencia.

## O que o script valida

A linha fica como `Código compatível` quando encontra um destes codigos de servico:

- `11.04` ou `1104`
- `16.01` ou `1601`
- `16.02` ou `1602`

Quando nao encontra codigo compativel, o script verifica se a descricao tem relacao com:

- transporte
- descarga
- armazenamento
- armazenagem
- deposito
- carga
- guarda de bens
- arrumacao

A comparacao da descricao usa normalizacao de texto, remocao de acentos, comparacao por similaridade e termos relacionados.

## Colunas da planilha

- Nome do arquivo
- Código do serviço encontrado
- Descrição do serviço encontrada
- Status da validação
- Observações
- Similaridade descrição (%)
- Método de leitura
- Confiança OCR (%)

O script nao extrai numero da nota, tipo da nota nem valor da nota.

## Status e cores

- Linha verde: `Código compatível`
- Linha amarela: `Descrição relacionada, mas código incompatível ou vazio`
- Linha vermelha: `Informação não coincidente` ou `Erro na leitura`

## Estratégia de OCR

O script primeiro tenta ler o texto direto do PDF. Ele usa OCR quando:

- o texto direto vem vazio ou pequeno demais;
- o texto direto existe, mas nao traz codigo/descricao com seguranca;
- a configuracao `usar_ocr_quando_sem_campos` estiver ativada.

Para evitar que uma fatura gigante trave o processamento, existem limites configuraveis:

- `max_paginas_texto_direto`: quantidade maxima de paginas lidas diretamente.
- `max_paginas_ocr`: quantidade maxima de paginas enviadas ao OCR.
- `max_paginas_pdf_para_ocr`: se o PDF tiver mais paginas que isso, o OCR e pulado.

O caminho do Tesseract esta configurado em `config.json`:

```json
"tesseract_cmd": "C:\\Users\\igor\\AppData\\Local\\Programs\\Tesseract-OCR\\tesseract.exe"
```

## Estrutura das pastas

- `entrada`: coloque aqui os PDFs que serao processados.
- `saida`: a planilha Excel sera salva aqui.
- `logs`: erros de processamento ficam registrados aqui.
- `config.json`: configuracoes faceis de trocar quando for para o servidor.

## Instalar dependencias

No PowerShell, dentro desta pasta do projeto:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Como usar

Coloque os PDFs na pasta `entrada` e rode:

```powershell
.\.venv\Scripts\python.exe analisar_notas.py
```

A planilha sera criada em:

```text
saida\analise_notas.xlsx
```

## Trocar a pasta de entrada no servidor

Edite o `config.json`:

```json
"pasta_entrada": "C:\\caminho\\da\\pasta\\no\\servidor"
```

Tambem da para passar a pasta direto no comando:

```powershell
.\.venv\Scripts\python.exe analisar_notas.py --entrada "C:\caminho\das\notas"
```

## Rodar sem OCR

Se quiser testar so a leitura direta do PDF:

```powershell
.\.venv\Scripts\python.exe analisar_notas.py --sem-ocr
```

## Ajustar a similaridade

O padrao esta em `75`. Para deixar mais rigido:

```powershell
.\.venv\Scripts\python.exe analisar_notas.py --limiar 85
```
