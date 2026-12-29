import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Importação dos dados financeiros
dados = pd.read_excel(
    "Controle Financeiro Empresarial.xlsx",
    sheet_name="Movimentações",
    usecols="A:J"
)

# Preparação das datas e cálculo dos dias de atraso
hoje = pd.Timestamp.today().normalize()

for coluna in ["Data de lançamento", "Vencimento", "Data de pagamento"]:
    dados[coluna] = pd.to_datetime(dados[coluna], dayfirst=True)

    if dados[coluna].dt.tz is not None:
        dados[coluna] = dados[coluna].dt.tz_localize(None)

    dados[coluna] = dados[coluna].dt.normalize()

dados["Dias de atraso"] = (hoje - dados["Vencimento"]).dt.days

# Identificação das movimentações vencidas e não liquidadas
em_aberto = dados["Data de pagamento"].isna()
vencidos = dados["Vencimento"] < hoje
contas_vencidas = dados[em_aberto & vencidos]

# Cálculo do valor total a pagar em atraso
pagar_vencidas = contas_vencidas[contas_vencidas["Tipo"] == "Despesa"]
total_pagar = pagar_vencidas["Valor"].sum()

# Cálculo do valor total a receber em atraso
receber_vencidas = contas_vencidas[contas_vencidas["Tipo"] == "Receita"]
total_receber = receber_vencidas["Valor"].sum()

# Identificação das movimentações liquidadas
liquidados = dados[dados["Data de pagamento"].notna()]

# Cálculo das receitas e despesas realizadas
receitas_realizadas = liquidados[liquidados["Tipo"] == "Receita"]["Valor"].sum()
despesas_realizadas = liquidados[liquidados["Tipo"] == "Despesa"]["Valor"].sum()

# Cálculo do saldo atual
saldo_atual = receitas_realizadas - despesas_realizadas

# Criação da tabela de indicadores financeiros
resumo = pd.DataFrame({
    "Indicador": [
        "Receitas realizadas",
        "Despesas realizadas",
        "Saldo atual",
        "Total a pagar em atraso",
        "Total a receber em atraso"
    ],
    "Valor": [
        receitas_realizadas,
        despesas_realizadas,
        saldo_atual,
        total_pagar,
        total_receber
    ]
})

# Exportação do relatório financeiro para Excel
with pd.ExcelWriter("relatorio_financeiro.xlsx", engine="openpyxl") as writer:
    resumo.to_excel(writer, sheet_name="Resumo", index=False)
    contas_vencidas.to_excel(writer, sheet_name="Contas Vencidas", index=False)
    pagar_vencidas.to_excel(writer, sheet_name="Pagamentos vencidos", index=False)
    receber_vencidas.to_excel(writer, sheet_name="Recebimentos vencidos", index=False)

# Alerta sobre pagamentos em atraso
if total_pagar > 0:
    print(f"ATENÇÃO: Existem R$ {total_pagar:.2f} em pagamentos vencidos.")
else:
    print("Não existem pagamentos vencidos.")

# Alerta sobre recebimentos em atraso
if total_receber > 0:
    print(f"ATENÇÃO: Existem R$ {total_receber:.2f} em recebimentos vencidos.")
else:
    print("Não existem recebimentos vencidos.")

# Abertura do relatório financeiro
arquivo = load_workbook("relatorio_financeiro.xlsx")

# Personalização dos cabeçalhos de todas as abas
for aba in arquivo.worksheets:
    for celula in aba[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill(fill_type="solid", fgColor="17365D")
        celula.alignment = Alignment(horizontal="center")

# Formatação dos valores monetários e das datas
for aba in arquivo.worksheets:
    for coluna in aba.columns:

        if coluna[0].value == "Valor":
            for celula in coluna[1:]:
                celula.number_format = '"R$" #,##0.00'

        elif coluna[0].value in [
            "Data de lançamento",
            "Vencimento",
            "Data de pagamento"
        ]:
            for celula in coluna[1:]:
                celula.number_format = "dd/mm/yyyy"

# Ajuste automático da largura das colunas
for aba in arquivo.worksheets:
    for coluna in aba.columns:
        maior_tamanho = 0

        for celula in coluna:
            if celula.value is not None:
                tamanho = len(str(celula.value))
                maior_tamanho = max(maior_tamanho, tamanho)

        letra = get_column_letter(coluna[0].column)
        aba.column_dimensions[letra].width = max(maior_tamanho + 3, 16)

# Salvamento do relatório formatado
arquivo.save("relatorio_financeiro.xlsx")

print("\nRelatório financeiro gerado com sucesso!")
