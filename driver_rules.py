"""Rules that assign every QuickBooks account to one of the simplified model's drivers."""

import openpyxl
SECT={"Revenue":"Revenue","Cost of Goods Sold":"COGS","Expenditures":"Expense","Other Revenue":"Other Revenue","Other Expenditures":"Other Expense"}
NET={"Gross Profit","Net Operating Revenue","Net Other Revenue","Net Revenue","Net Income"}
def parse(path):
    ws=openpyxl.load_workbook(path).active
    sec=cat=grp=''; out=[]
    for r in range(1,ws.max_row+1):
        lab=ws.cell(r,1).value; lab=lab.strip() if isinstance(lab,str) else ''
        val=ws.cell(r,2).value
        if lab in SECT: sec=cat=SECT[lab]; grp=''; continue
        major=len(lab)>2 and lab[1]==' ' and lab[0].isdigit()
        if major: cat=lab; grp=''
        if lab and isinstance(val,(int,float)) and not lab.startswith('Total ') and lab not in NET:
            acct=lab[:6] if len(lab)>7 and lab[:6].isdigit() and lab[6]==' ' else None
            out.append(dict(sec=sec,cat=cat,grp=grp,key=acct or lab,desc=lab,val=val))
            if not acct and not major: grp=lab      # budget lump lines (a label carrying an amount) act as a sub-group header
        elif lab and val is None and not major and not lab.startswith('Total '):
            grp=lab
    return out
# driver codes
DRIVERS = {
 '2':'Gross tuition','3':'Financial aid & discounts','4':'State scholarship programs','5':'Fees & tuition insurance',
 '6':'Giving & contributions','7a':'Other income (auxiliary, misc, athletics)','7b':'Interest income',
 '8':'Instructional salaries','9':'Administrative & maintenance salaries','10a':'Payroll taxes','10b':'Benefits (medical, dental, retirement)',
 '10c':'Staff tuition benefit','11':'Food service','12':'Facilities, utilities & maintenance','13':'Instruction, athletics & technology',
 '14':'Administration & other operating','15':'Debt service (mortgage)','X':'Excluded / non-operating'}
AID={'400193','400194','400195','400196','400199','400201'}
AID_RETIRED={'500372','500373','500374','500375','500369','500371'}   # financial aid booked as expense accounts in FY24-26
STATE={'400187','400188','400189'}
GIVING={'400080','400081','400084','400191','400192'}
INTEREST={'400124','400125','400182'}
INSTR_SAL={'500276','500277','500278','500279'}
ADMIN_SAL={'500275','500280','500272'}
PAYTAX={'500274','500273'}
BENEF={'500267','500268','500269','500271'}
def assign(x):
    sec,cat,grp,key=x['sec'],x['cat'],x['grp'],x['key']
    if sec=='Other Revenue' or sec=='Other Expense': return 'X',1,'Development fund (non-operating)'
    if sec in('Revenue','COGS'):
        if key=='400186': return '2',1,''
        if key in STATE: return '4',1,''
        if key in AID: return '3',1,''
        if key in GIVING: return '6',1,''
        if key in INTEREST: return '7b',1,''
        if cat.startswith('5 Athletic'): return '13',-1,'Athletic income nets against athletic expense (the budget carries athletics net)'
        if cat.startswith('1 Tuition'): return '5',1,''
        return '7a',1,''
    # expenses
    if key in AID_RETIRED: return '3',-1,'Aid booked as an expense in FY24-FY26; sign flipped to match the budget'
    if grp.startswith('Child Care Expenses'): return '7a',-1,'Child-care cost nets against Cat Quest / Summer Quest income (the budget carries it net)'
    if grp=='Depreciation expense ADJ': return 'X',1,'Non-cash depreciation'
    if cat.startswith('1 Salaries'):
        if key in INSTR_SAL: return '8',1,''
        if key in ADMIN_SAL: return '9',1,''
        if key in PAYTAX: return '10a',1,''
        if key=='500270': return '10c',1,''
        return '10b',1,''
    if cat.startswith('2 Instructional'): return '13',1,''
    if cat.startswith('3 Operations'):
        if grp=='Food Service' or key=='Food Service': return '11',1,''
        if grp.startswith('Maintenance') or grp=='Utilities' or key in('Maintenance-Budget Only','Equipment - Facilities'): return '12',1,''
        if key=='500357': return '13',1,'Outsourced tech support'
        return '14',1,''
    if cat.startswith('4 Administrative'):
        if grp=='Debt Service' or key in('500123','500125'): return '15',1,''
        if grp=='Technology Expenses' or key=='Technology Expenses': return '13',1,''
        return '14',1,''
    if cat.startswith('5 Athletic'): return '13',1,''
    return '14',1,'Default for unclassified expense'
ORDER = ['2', '3', '4', '5', '6', '7a', '7b', '8', '9', '10a', '10b', '10c', '11', '12', '13', '14', '15', 'X']
REV_CODES = {'2', '3', '4', '5', '6', '7a', '7b'}
