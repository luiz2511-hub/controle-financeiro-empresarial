# Controle Financeiro Empresarial

Projeto de portfólio em Ciência de Dados que combina Excel e Python para responder a duas perguntas de uma rotina financeira: quanto já entrou ou saiu do caixa e quais contas ainda exigem acompanhamento? Os dados da demonstração são fictícios.

## Da movimentação ao relatório

A planilha **Controle Financeiro Empresarial.xlsx** reúne dez lançamentos de exemplo. A aba **Movimentações** registra receitas e despesas com categoria, valor, vencimento, data de pagamento e forma de pagamento. **Categorias** organiza os tipos de lançamento. **Fluxo de Caixa** compara valores previstos e realizados, e **Dashboard** apresenta gráficos para acompanhar o desempenho financeiro.

A automação lê a aba **Movimentações** com Pandas e considera liquidado cada lançamento com data de pagamento preenchida. Uma conta entra na lista de vencidas quando está sem pagamento e seu vencimento é anterior ao dia da execução. Assim, uma conta que vence hoje só passa a aparecer em atraso amanhã, se continuar em aberto.

| Indicador | Como é calculado |
| --- | --- |
| Receitas realizadas | Soma das receitas liquidadas |
| Despesas realizadas | Soma das despesas liquidadas |
| Saldo atual | Receitas realizadas menos despesas realizadas |
| Total a pagar em atraso | Soma das despesas vencidas em aberto |
| Total a receber em atraso | Soma das receitas vencidas em aberto |

O programa exibe alertas de pagamentos e recebimentos no terminal. Com Openpyxl, formata o relatório Excel em quatro abas: **Resumo**, **Contas Vencidas**, **Pagamentos vencidos** e **Recebimentos vencidos**. As listas detalhadas incluem os dias de atraso na data da análise.

## Arquivos

| Arquivo | Finalidade |
| --- | --- |
| `Controle Financeiro Empresarial.xlsx` | Planilha de entrada, fluxo de caixa e dashboard |
| `automação.py` | Leitura das movimentações, cálculo dos indicadores e exportação |
| `relatorio_financeiro.xlsx` | Relatório de demonstração, que pode ser aberto antes de executar o código |
| `requirements.txt` | Versões de Pandas e Openpyxl usadas no projeto |
| `.gitignore` | Exclusões de arquivos locais e temporários |

## Instalação e execução no Windows

Com Python instalado e o comando `py` disponível, abra o terminal na pasta do projeto. Crie um ambiente virtual e instale as dependências:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Feche o relatório caso esteja aberto no Excel e execute:

```powershell
.\.venv\Scripts\python.exe automação.py
```

Se as dependências já estiverem instaladas no Python selecionado por `py`, use `py automação.py`. Mantenha o nome da planilha de entrada, da aba **Movimentações** e dos cabeçalhos nas colunas A a J. Cada execução atualiza `relatorio_financeiro.xlsx` na mesma pasta e preserva a planilha de entrada.

## Aplicação administrativa e financeira

O resumo permite à equipe financeira conferir o saldo realizado sem somar lançamentos manualmente. As listas separadas de pagamentos e recebimentos ajudam o setor administrativo a organizar cobranças e priorizar pendências. O projeto demonstra habilidades de tratamento de datas, análise tabular e automação de uma rotina de escritório com resultados conferíveis no Excel.
