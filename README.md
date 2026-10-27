# Radar de Preços

Aplicativo de desktop que automatiza o trabalho repetitivo de catálogo de uma loja virtual: prepara planilhas para importar no ERP, coleta dados de produtos na web e compara os seus preços com os de um concorrente.

Criado para a operação de um e-commerce de iluminação, onde essas tarefas eram feitas à mão, produto por produto.

## O que ele faz

| Módulo | Entrada | Saída |
|---|---|---|
| **Separador de planilha** | Excel ou CSV com milhares de linhas | Vários CSV menores (padrão: 4.500 linhas cada), no limite que o ERP aceita importar |
| **Coleta de produtos** | Planilha com os códigos (SKU) | Planilha com link, título, imagens, preço à vista e preço a prazo de cada produto |
| **Comparador de preços** | Planilha da coleta + coluna com o seu preço | Relatório com a diferença em R$ e em % para cada produto |

```mermaid
flowchart LR
    A[Planilha<br/>SKU + seu preço] --> B[Coleta com Selenium<br/>busca cada código no site]
    B --> C[Planilha de produtos<br/>título, fotos, preços]
    C --> D[Comparador<br/>diferença R$ e %]
    D --> E[Relatório .xlsx]
```

## Destaques técnicos

- **Interface sem travar**: cada tarefa roda em uma thread separada e o log aparece em tempo real na tela.
- **Seletores com plano B**: o título do produto é buscado com três seletores CSS e um XPath de reserva, para continuar funcionando quando o site muda o layout.
- **Navegador em modo headless**: o Chrome roda invisível e o driver é baixado automaticamente (`webdriver-manager`).
- **Configuração centralizada**: site, seletores e nomes de colunas ficam todos em `config.py`; trocar de concorrente não exige mexer no código.
- **Executável único**: empacotado com PyInstaller para a equipe usar sem instalar Python.

## Como rodar

Requer Python 3.10+ e Google Chrome instalado.

```bash
pip install -r requirements.txt
python main.py
```

Antes de usar a coleta e o comparador, ajuste em `config.py` o endereço do site (`URL_BASE_CONCORRENTE`) e os seletores da página de produto.

## Gerar o executável (.exe)

```bash
pip install pyinstaller
python -m PyInstaller RadarDePrecos.spec
```

O arquivo sai em `dist/RadarDePrecos.exe`.

## Estrutura

```
main.py              Interface (CustomTkinter) e controle das threads
file_splitter.py     Separador de planilhas (pandas)
web_scraper.py       Coleta de dados dos produtos (Selenium)
price_comparator.py  Comparação de preços e relatório (openpyxl)
config.py            Site, seletores, colunas e limites
RadarDePrecos.spec   Receita do PyInstaller
```

## Uso responsável

Use a coleta apenas em páginas públicas, respeitando os termos de uso e o `robots.txt` do site, e com intervalos entre as buscas.

---

Feito por [Lucas Duarte](https://www.linkedin.com/in/lucas-duarte-59b95b67) · Analista de QA e e-commerce · Florianópolis/SC
