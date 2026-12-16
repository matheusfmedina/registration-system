from docx import Document
from datetime import datetime
from docx2pdf import convert
import pandas as pd
import os

applicant = input("Enter the applicant's name: ")

df = pd.read_excel('items.xlsx')
df.columns = df.columns.str.strip()

cat_map = {
        'CATEGORY A': ('☒','☐','☐'),
        'CATEGORY B': ('☐','☒','☐'),
        'CATEGORY C': ('☐','☒','☐'),
        'CATEGORY D': ('☐','☐','☒')
    }

impact_map = {
        'HIGH IMPACT': ('☒','☐','☐'),
        'MEDIUM IMPACT': ('☐','☒','☐'),
        'LOW IMPACT': ('☐','☐','☒')
    }

priority_map = {
        'HIGH': ('☒','☐','☐'),
        'MEDIUM': ('☐','☒','☐'),
        'LOW': ('☐','☐','☒')
    }


for _, line in df.iterrows():
        
    desc = str(line['DESCRIPTION'])
    cat = str(line['CATEGORY'].upper())
    price = f"{float(line['PRICE']):.2f}".replace('.', ',')
    un = str(line['UNIT'])
    impact = str(line['IMPACT'].upper())
    priority = str(line['PRIORITY'].upper())
    now = datetime.now()

    doc = Document('template.docx')

    caa, cab, cad = cat_map.get(cat, ('☐','☐','☐'))
    hi, mi, li = impact_map.get(impact, ('☐','☐','☐'))
    h, m, l = priority_map.get(priority, ('☐','☐','☐'))

    elements = list(doc.paragraphs)

    for table in doc.tables:
       for row in table.rows:
        for cell in row.cells:
            elements.extend(cell.paragraphs)

    replacements = {
        '((applicant))': applicant,
        '((description))': desc,
        '((price))': price,
        '((un))': un,
        '((category))': cat,
        '((date))': now.strftime('%d/%m/%y'),

        '((caa))': caa,
        '((cab))': cab,
        '((cad))': cad,

        '((hi))': hi,
        '((mi))': mi,
        '((li))': li,

        '((h))': h,
        '((m))': m,
        '((l))': l
    }

    for paragraph in elements:
        for run in paragraph.runs:
            for marker, value in replacements.items():
                if marker in run.text:
                    run.text = run.text.replace(marker, value)

    char = '<>:"/\\|?*'
    filename = desc.translate(
        str.maketrans(char, ' ' * len(char))
        )

    file = (filename + '.docx')
    doc.save(file)
    convert(file, filename + '.pdf')

    os.remove(filename + '.docx')
