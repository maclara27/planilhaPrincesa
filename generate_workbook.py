import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Create workbook and sheets
wb = openpyxl.Workbook()
# Remove default sheet and create our two sheets
default_sheet = wb.active
wb.remove(default_sheet)

# Sheet 1: Buscador
buscador = wb.create_sheet(title="Buscador")
# Apply header style (dark blue background with white font) for top row (row 1)
header_fill = PatternFill(start_color="003366", end_color="003366", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
for col in range(1, 12):  # up to column K for safety
    cell = buscador.cell(row=1, column=col, value="")
    cell.fill = header_fill
    cell.font = header_font

# Search fields labels and empty input cells
labels = ["Ponto Inicial / Origem:", "Ponto Final / Destino:", "Bairro ou Via no Caminho:"]
for i, label in enumerate(labels, start=2):
    buscador.cell(row=i, column=1, value=label)
    input_cell = buscador.cell(row=i, column=2, value="")
    # Style input cells with light gray/blue background and border
    input_fill = PatternFill(start_color="DDEEFF", end_color="DDEEFF", fill_type="solid")
    thin = Side(border_style="thin", color="000000")
    input_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    input_cell.fill = input_fill
    input_cell.border = input_border

# Headers for results starting at row 6
result_headers = ["Código da Linha", "Nome Oficial (Relatório)", "Origem", "Destino", "Bairros e Vias Principais", "Print Telematics", "Print Moovit", "Link Moovit", "Observações"]
header_row = 6
for col_idx, header in enumerate(result_headers, start=1):
    cell = buscador.cell(row=header_row, column=col_idx, value=header)
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")

# Formula in A7 (row 7, column 1)
formula = '=IFERROR(FILTER(Base_de_Linhas!A2:I500, (IF(B2="", TRUE, ISNUMBER(SEARCH(B2, Base_de_Linhas!C2:C500)))) * (IF(B3="", TRUE, ISNUMBER(SEARCH(B3, Base_de_Linhas!D2:D500)))) * (IF(B4="", TRUE, ISNUMBER(SEARCH(B4, Base_de_Linhas!E2:E500))))), "Nenhuma linha encontrada com esses filtros.")'
buscador.cell(row=7, column=1, value=formula)

# Adjust row height for rows 7-30
for r in range(7, 31):
    buscador.row_dimensions[r].height = 120
# Adjust column width for F and G (columns 6 and 7)
for col in [6, 7]:
    buscador.column_dimensions[get_column_letter(col)].width = 35

# Sheet 2: Base_de_Linhas
base = wb.create_sheet(title="Base_de_Linhas")
# Freeze header row and enable filter (auto filter)
base.freeze_panes = base["A2"]
base.auto_filter.ref = "A1:I1"

# Header row
base_headers = ["Código da Linha", "Nome Oficial (Relatório)", "Origem", "Destino", "Bairros e Vias Principais", "Print Telematics", "Print Moovit", "Link Moovit", "Observações"]
for col_idx, header in enumerate(base_headers, start=1):
    cell = base.cell(row=1, column=col_idx, value=header)
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")

# Example data rows (2-4)
example_data = [
    ["001", "Linha A", "Estação X", "Estação Y", "Bairro 1, Rua A", "", "", "http://moovit.example.com/1", ""],
    ["002", "Linha B", "Estação M", "Estação N", "Bairro 2, Rua B", "", "", "http://moovit.example.com/2", ""],
    ["003", "Linha C", "Estação P", "Estação Q", "Bairro 3, Rua C", "", "", "http://moovit.example.com/3", ""],
]
for row_idx, row_vals in enumerate(example_data, start=2):
    for col_idx, val in enumerate(row_vals, start=1):
        base.cell(row=row_idx, column=col_idx, value=val)

# Adjust row height for rows 2-100
for r in range(2, 101):
    base.row_dimensions[r].height = 120
# Adjust column width for F and G (6 and 7)
for col in [6, 7]:
    base.column_dimensions[get_column_letter(col)].width = 35

# Save workbook
output_path = "Buscador_Linhas_Monitoramento.xlsx"
wb.save(output_path)
print(f"Workbook saved to {output_path}")
