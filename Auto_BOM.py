from pathlib import Path
import pandas as pd
import os
import numpy as np

from pycatia import catia
from pycatia.product_structure_interfaces.assembly_convertor import AssemblyConvertor
from pycatia.product_structure_interfaces.product_document import ProductDocument


file_type = "XLS"

application = catia()
product_document: ProductDocument = application.active_document
product = product_document.product

bom = product.get_item("BillOfMaterial")
assembly_convertor = AssemblyConvertor(bom.com_object)

details_top = ("Quantity", "Part Number", "Type", "Nomenclature", "Definition", "Revision", "Source")
details_recap = ("Quantity", "Part Number")

assembly_convertor.set_current_format(details_top)
assembly_convertor.set_secondary_format(details_recap)

xls_path = Path(product.path().parent, product.name + ".xls")

assembly_convertor.print(file_type, xls_path, product)



df = pd.read_excel(xls_path, sheet_name="Sheet1")

df.columns = ['Quantity', 'Part_Number', 'Type', 'Nomenclature', 'Definition',
       'Revision', 'Source']
df = df.drop(labels=[0, 1, 2], axis=0)

ndx = np.arange(len(df)) + 1
df.index = ndx

df = df[df['Type'].notna()]
df.to_excel('BOM.xlsx')

os.startfile("BOM.xlsx")
