import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
import os


def create_sample_data():
    data = {
        'month': ['Jan', 'Jan', 'Fev', 'Fev', 'Mar', 'Mar', 'Abr', 'Abr'],
        'product': ['Notebook', 'Mouse', 'Notebook', 'Teclado', 'Mouse', 'Notebook', 'Teclado', 'Mouse'],
        'quantity': [2, 10, 1, 5, 8, 3, 4, 12],
        'revenue': [8000, 500, 4000, 750, 400, 12000, 600, 600]
    }
    df = pd.DataFrame(data)
    df.to_csv('vendas.csv', index=False)
    print("Arquivo vendas.csv criado")
    return df


def process_sales(file_path='vendas.csv'):
    df = pd.read_csv(file_path)
    monthly = df.groupby('month')['revenue'].sum().reset_index()
    monthly = monthly.sort_values('revenue', ascending=False)
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumo Mensal"
    
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    
    headers = ['Mes', 'Receita (R$)', '% do Total']
    total_revenue = monthly['revenue'].sum()
    
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
    
    for idx, row in monthly.iterrows():
        row_num = idx + 2
        ws.cell(row=row_num, column=1, value=row['month']).border = thin_border
        ws.cell(row=row_num, column=2, value=row['revenue']).border = thin_border
        ws.cell(row=row_num, column=2).number_format = 'R$ #,##0.00'
        percentage = (row['revenue'] / total_revenue) * 100
        ws.cell(row=row_num, column=3, value=f"{percentage:.1f}%").border = thin_border
        ws.cell(row=row_num, column=3).alignment = Alignment(horizontal="center")
    
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 15
    
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Receita por Mes"
    chart.y_axis.title = 'R$'
    chart.x_axis.title = 'Mes'
    data = Reference(ws, min_col=2, min_row=1, max_row=len(monthly)+1)
    cats = Reference(ws, min_col=1, min_row=2, max_row=len(monthly)+1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    ws.add_chart(chart, "E2")
    
    output_file = "relatorio_vendas.xlsx"
    wb.save(output_file)
    print(f"Relatorio gerado: {output_file}")
    print(f"Total de receita: R$ {total_revenue:,.2f}")
    return output_file


if __name__ == "__main__":
    if not os.path.exists('vendas.csv'):
        create_sample_data()
    process_sales()
