import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Create workbook and sheet
wb = openpyxl.Workbook()
# Remove default sheet
default = wb.active
wb.remove(default)

# Sheet: Catalogo_de_Linhas
sheet = wb.create_sheet(title='Catalogo_de_Linhas')

# -------------------------------------------------
# Banner (rows 1-2, merged A:G)
banner_text = ('COMO USAR: 1) Para achar uma linha, aperte Ctrl + F e digite um bairro ou terminal. '
               '2) Para adicionar uma linha nova, preencha no final da tabela e use Inserir > Imagem > Inserir imagem na célula.')
# Merge cells A1:G2
sheet.merge_cells('A1:G2')
cell_banner = sheet['A1']
cell_banner.value = banner_text
# Light blue background (soft blue) – use a pastel color e.g., 99CCFF
banner_fill = PatternFill(start_color='99CCFF', end_color='99CCFF', fill_type='solid')
cell_banner.fill = banner_fill
# Font: dark (black), size 12, wrap text
cell_banner.font = Font(color='000000', size=12)
cell_banner.alignment = Alignment(wrap_text=True, vertical='center')
# Row height 45
sheet.row_dimensions[1].height = 45
sheet.row_dimensions[2].height = 45

# -------------------------------------------------
# Header row (row 4)
headers = [
    'Código da Linha',
    'Nome Oficial (Relatório)',
    'Ponto Inicial e Final',
    'Bairros e Vias Principais',
    'Print Telematics',
    'Print / Link Moovit',
    'Observações'
]
header_fill = PatternFill(start_color='003366', end_color='003366', fill_type='solid')
header_font = Font(color='FFFFFF', bold=True, size=12)
for col_idx, header in enumerate(headers, start=1):
    c = sheet.cell(row=4, column=col_idx, value=header)
    c.fill = header_fill
    c.font = header_font
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
# Row height 32
sheet.row_dimensions[4].height = 32
# Freeze panes above row 4
sheet.freeze_panes = sheet['A5']
# Enable auto‑filter on header row
sheet.auto_filter.ref = f'A4:{get_column_letter(len(headers))}4'

# -------------------------------------------------
# Column widths (generous)
col_widths = {
    'A': 18,
    'B': 35,
    'C': 32,
    'D': 40,
    'E': 38,
    'F': 38,
    'G': 35,
}
for col, width in col_widths.items():
    sheet.column_dimensions[col].width = width

# -------------------------------------------------
# Light‑gray border style for all cells
thin_gray = Side(border_style='thin', color='CCCCCC')
border_all = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

# Example data rows (5 and 6)
example_rows = [
    ['001', 'Linha A', 'Estação X → Estação Y', 'Bairro 1, Rua A', '', '', ''],
    ['002', 'Linha B', 'Estação M → Estação N', 'Bairro 2, Rua B', '', '', '']
]
for r_idx, row_vals in enumerate(example_rows, start=5):
    for c_idx, value in enumerate(row_vals, start=1):
        cell = sheet.cell(row=r_idx, column=c_idx, value=value)
        cell.alignment = Alignment(wrap_text=True, vertical='center')
        cell.border = border_all
    # Row height for prints
    sheet.row_dimensions[r_idx].height = 130

# -------------------------------------------------
# Apply border and wrap to remaining empty cells up to row 60 (to keep formatting consistent)
for row in range(5, 61):
    for col in range(1, len(headers) + 1):
        cell = sheet.cell(row=row, column=col)
        # If cell is empty, still set style
        if cell.value is None:
            cell.value = ''
        cell.alignment = Alignment(wrap_text=True, vertical='center')
        cell.border = border_all

# Save workbook
output_file = 'Buscador_Linhas_Monitoramento.xlsx'
wb.save(output_file)
print(f'Workbook saved to {output_file}')
