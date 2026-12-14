"""Fictional workbook layout for the reconciliation example and tests."""
from openpyxl import Workbook
from openpyxl.styles import PatternFill


def make_inputs(folder):
    clients = folder / 'clients'
    clients.mkdir()
    current = clients / 'example.xlsx'
    wb = Workbook()
    inputs = wb.active
    inputs.title = 'Inputs'
    for row, label, value in [(5,'Host','Example Host'),(6,'Listing','Example Listing'),(7,'Property','Example Property'),(8,'Year',2025),(9,'Updated','01/01/2025')]:
        inputs.cell(row,1,label)
        inputs.cell(row,2,value)
    inputs['E5'] = .05
    inputs['E6'] = .10
    data = wb.create_sheet('Airbnb Data')
    data['A3'] = 'Reservations'
    headers = ['Confirmation code','Guest name','Start date','End date','Nights','Booked on','Listing','Earnings','Stay amount','Cleaning fee','Airbnb service fee','Property taxes','VAT base','VAT','Tourist tax','Invoice total','Commissionable amount','Commission','Link','Description','Verification','Month','Year','Invoiced?']
    for col, value in enumerate(headers, 1):
        data.cell(5,col,value)
    old = ['DIRECT-001','Guest A','2025-01-01','2025-01-03',2,'2024-12-01','Example Listing',90,100,0,10,5,100,5,0,100,85,8.5,'','Historical record','Verified',1,2025,'Yes']
    for col, value in enumerate(old,1):
        data.cell(6,col,value).fill = PatternFill('solid',fgColor='EEEEEE')
    data.auto_filter.ref='A5:X6'
    summary=wb.create_sheet('Summary')
    summary['D5']=2025
    for col, value in zip('EFGHIJ',['Guest Invoices','Net Bank','VAT','Amount Excluding VAT','Tourist Tax (TMT)','Example Management Commission']):
        summary[f'{col}6']=value
    for row in range(7,20):
        summary[f'D{row}']=row-6 if row<19 else 'Total'
        for col in 'EFGHIJ':
            summary[f'{col}{row}']=0
    wb.save(current)
    source=folder/'reservations.xlsx'
    wb=Workbook(); ws=wb.active; ws.title='Sheet1'
    ws.append(['Confirmation code','Host','Listing','Guest name','Start date','End date','Nights','Booked on','Earnings','Stay amount','Cleaning fee','Airbnb service fee','Property taxes'])
    ws.append(['DIRECT-002','Example Host','Example Listing','Guest B','2025-01-10','2025-01-12',2,'2024-12-02',180,190,10,20,14])
    wb.save(source)
    selection=folder/'clients.csv'; selection.write_text('Run,Client,Workbook\nYes,Example Client,example.xlsx\n',encoding='utf-8')
    return clients,current,source,selection

