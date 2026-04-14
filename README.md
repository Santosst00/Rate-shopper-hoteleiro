# Rate Shopper Hoteleiro

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-App-FF4B4B?logo=streamlit&logoColor=white)
![Playwright](https://img.shields.io/badge/Playwright-Web%20Scraping-2EAD33?logo=playwright&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-Data%20Processing-150458?logo=pandas&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/OpenPyXL-Excel-217346)
![Status](https://img.shields.io/badge/Status-Portfolio%20Prototype-6f42c1)

Aplicacao local em Python para comparar tarifas de um hotel principal com uma cesta competitiva na Booking.com e gerar um Excel em formato de grade tarifaria.

## Resumo

Este projeto foi desenvolvido como prototipo funcional de um rate shopper hoteleiro com foco em:

- coleta automatizada de tarifas na Booking
- matching de hoteis com fuzzy matching
- consolidacao de dados por data
- geracao de Excel comparativo
- interface simples para operacao manual

O objetivo e transformar um processo manual de benchmark tarifario em uma ferramenta mais rapida, organizada e auditavel para analise de revenue management.

## Features

- Busca hotel a hotel com multiplos termos de pesquisa
- Matching fuzzy com `rapidfuzz`
- Captura de tarifa com fallback entre card de busca e pagina do hotel
- Filtros de ocupacao:
  - adultos
  - criancas
  - idades das criancas
  - quartos
- Regra de tarifa:
  - menor tarifa disponivel
  - menor tarifa com cafe da manha
  - menor tarifa com cancelamento gratis
- Exportacao em Excel com:
  - aba `Dados Coletados`
  - aba `Grade Tarifaria`
- Interface em Streamlit para execucao local

## Arquitetura

```text
Streamlit UI (app.py)
        |
        v
Subprocess runner (collector.py)
        |
        v
Coleta + matching + consolidacao + Excel (rate_shopper_service.py)
```

### Responsabilidades

- `app.py`
  Interface do usuario, configuracao da coleta, exibicao dos dados e download do Excel.

- `collector.py`
  Entrada enxuta para execucao por subprocesso, mantendo o fluxo mais estavel no Windows.

- `rate_shopper_service.py`
  Lida com scraping, matching, consolidacao, grade tarifaria e exportacao.

## Screenshots

### Home

![Tela inicial](docs/screenshots/Rate%20Shopper%20Hoteleiro_home.png)

### Dados coletados

![Dados coletados](docs/screenshots/Rate%20Shopper%20Hoteleiro_coleta.png)

### Excel / planilha gerada

![Planilha gerada](docs/screenshots/Rate%20Shopper%20Hoteleiro_planilha.png)

## Como funciona

1. O usuario informa destino, hotel principal, concorrentes, periodo e ocupacao.
2. O Streamlit cria um arquivo temporario de configuracao.
3. O `collector.py` executa a coleta por subprocesso.
4. O `rate_shopper_service.py` pesquisa os hoteis, tenta casar os nomes e extrai as tarifas.
5. O sistema gera um Excel com dados coletados e grade tarifaria.

## Stack

- Python
- Streamlit
- Playwright
- pandas
- openpyxl
- rapidfuzz

## Requisitos

- Python 3.11 ou superior
- Windows recomendado para o fluxo atual
- Chromium instalado via Playwright

## Instalacao

Crie e ative um ambiente virtual:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

Instale as dependencias:

```powershell
pip install -r requirements.txt
```

Instale o navegador do Playwright:

```powershell
playwright install chromium
```

## Execucao

Rode a interface:

```powershell
streamlit run app.py
```

Depois preencha:

- destino
- hotel principal
- concorrentes
- data inicial
- quantidade de dias
- ocupacao
- tipo de tarifa

Ao final da coleta, a aplicacao:

- mostra os dados coletados
- mostra a grade tarifaria
- libera o download do Excel

## Saida gerada

### Dados Coletados

Inclui campos como:

- data
- hotel pesquisado
- termo de busca
- hotel encontrado
- tarifa coletada
- valor numerico
- origem do preco
- score de match
- codigo de status

### Grade Tarifaria

A grade e organizada com:

- hotel principal
- media cesta competitiva
- diferenca % vs media
- concorrentes por linha
- datas por coluna

## Limitacoes atuais

- A Booking e um site dinamico e pode mudar o layout sem aviso.
- O projeto foi pensado para uso local e demonstracao tecnica.
- A captura da tarifa ainda pode exigir calibracao fina dependendo do hotel e da oferta exibida.
- Nao utiliza API oficial da Booking.

## Proximos passos

- melhorar a selecao de ofertas na pagina do hotel
- criar modo de auditoria com logs e HTML salvo
- aproximar o Excel de layouts executivos de revenue management
- empacotar a aplicacao como `.exe` para Windows

## Portfolio Note

Este repositorio representa uma base de portfolio e prova de conceito tecnica. O foco foi demonstrar:

- modelagem de fluxo local com Streamlit
- automacao com Playwright
- tratamento de dados com pandas
- geracao de Excel operacional com openpyxl
- preocupacao com usabilidade e legibilidade
