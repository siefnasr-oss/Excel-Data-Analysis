import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import PieChart, Reference
from openpyxl.chart.series import DataPoint
from collections import defaultdict
from termcolor import colored
print(colored("Working...", 'red'))

countries_dishes = defaultdict(int)
countries_sales = defaultdict(float)

def load_workbook_and_sheet (file_name, sheet_name):
    """Load The Workbook (menu_items.xlsx) In (wb) And The Sheet (menu_items) In (st)"""
    wb = openpyxl.load_workbook(file_name)
    st = wb[sheet_name]
    return wb, st


def create_new_workbook_and_sheet (sheet_name):
    """ Create New Workbook (nwb => menu_items_statistics.xlsx) And New Sheet (nst => menu_items) To Save Statistics"""
    nwb = openpyxl.Workbook()
    nwb['Sheet'].title = sheet_name
    nst = nwb[sheet_name]
    return nwb, nst

def load_data_from_menu_items (wb, st, countries_dishes, countries_sales):
    """Load Data From 'menu_items.xlsx' SpreadSheet And Add It In (countries_dishes, countries_sales) Dictionaries"""
    for row in range(2, st.max_row + 1):
        country = st['C' + str(row)].value
        total_price = st['D' + str(row)].value
        countries_dishes[country] += 1
        countries_sales[country] += total_price


def add_dicts_data_to_nwb (nwb, nst, countries_dishes, countries_sales):
        """Add (countries_dishes) Dict Data To (menu_items_statistics.xlsx) Workbook And Else (countries_sales) Dict Data"""
        row = 2
        number_of_all_dishes = sum(countries_dishes.values())
        for country, percentage in countries_dishes.items():
            nst['B' + str(row)] = country
            nst['C' + str(row)] = (percentage / number_of_all_dishes) * 100
            row += 1
        row = 2
        for sales in countries_sales.values():
            nst['D' + str(row)] = sales
            row += 1

        nst['A' + str(nst.max_row + 1)] = 'Total'
        nst['A' + str(nst.max_row)].font = Font(bold= True, name= 'Arial')
        nst['A' + str(nst.max_row)].fill = PatternFill(fill_type= 'solid', fgColor= 'FFFFFF00')
        nst['D' + str(nst.max_row)] = f"=SUM(D2:{nst['D' + str(nst.max_row - 1)].coordinate})"
        nst['D' + str(nst.max_row)].font = Font(bold= True)
        nst.freeze_panes = 'A2'


def improve_new_workbook (nwb, nst):
    """Improve Appearance Of New Workbook (menu_items_statistics.xlsx) Like => Font, Colores, Sizes And Dimensions """
    nst['B1'] = 'Cuisine Category' ; nst['B1'].font = Font(bold= True, name= 'Arial') ; nst['B1'].fill = PatternFill(fill_type= 'solid', fgColor= 'FFFFFF00')
    nst['C1'] = 'Items Percentage' ; nst['C1'].font = Font(bold= True, name= 'Arial') ; nst['C1'].fill = PatternFill(fill_type= 'solid', fgColor= 'FFFFFF00')
    nst['D1'] = 'Total Price' ; nst['D1'].font = Font(bold= True, name= 'Arial') ; nst['D1'].fill = PatternFill(fill_type= 'solid', fgColor= 'FFFFFF00')

    nst.column_dimensions['B'].width = 20
    nst.column_dimensions['C'].width = 20
    nst.column_dimensions['D'].width = 20

    for row in range(1, nst.max_row + 1):
        nst['A' + str(row)].alignment = Alignment(horizontal= 'center', vertical= 'center')
        nst['B' + str(row)].alignment = Alignment(horizontal= 'center', vertical= 'center')
        nst['C' + str(row)].alignment = Alignment(horizontal= 'center', vertical= 'center')
        nst['D' + str(row)].alignment = Alignment(horizontal= 'center', vertical= 'center')


def add_chart (nwb, nst):

    chart = PieChart()

    data = Reference(
        nst,
        min_col= 3,
        min_row= 2,
        max_col= 3,
        max_row= nst.max_row - 1
    )

    chart.add_data(data)

    categories = Reference(
        nst,
        min_col= 2,
        min_row= 2,
        max_col= 2,
        max_row= nst.max_row - 1
    )

    chart.set_categories(categories)
    chart.title = 'Items Percentage'
    slice_part = DataPoint(idx=0, explosion= 20)
    chart.series[0].data_points = [slice_part]
    nst.add_chart(chart, f'A{nst.max_row + 5}')
    


def save_wb(nwb):
    """Save The New Workbook"""
    nwb.save('menu_items_statistics.xlsx')



wb, st = load_workbook_and_sheet('menu_items.xlsx', 'menu_items')
nwb, nst = create_new_workbook_and_sheet('menu_items')
load_data_from_menu_items(wb, st, countries_dishes, countries_sales)
add_dicts_data_to_nwb(nwb, nst, countries_dishes, countries_sales)
improve_new_workbook(nwb, nst)
add_chart(nwb, nst)
save_wb(nwb)

print(colored('Done Work Sir.', 'green'))
