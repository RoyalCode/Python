# Cencosud
import pandas as pd
import numpy as np
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import numbers

from openpyxl.styles import Alignment
import fitz  # PyMuPDF
import csv
import re

# Abrir el archivo PDF
pdf_path = r"C:\Users\Jose-Ricardo.Morales\OneDrive - Unilever\Cartera\PROYECTOS\Cash App Cross Andina\Python\Cenco\CENCO.pdf"
doc = fitz.open(pdf_path)

# Prepare a list to store extracted lines and data
extracted_data = []

# Iterate through each page in the PDF
for page in doc:
    text = page.get_text()
    lines = text.split('\n')
    for line in lines:
        if line.startswith("FPM"):
            # Extract 'Documento' starting with PMP
            documento_match = re.search(r"FPM\d+", line)
            documento = documento_match.group(0) if documento_match else "N/A"

            # Extract 'VALOR PAG' which is the last numeric value in the line
            valor_match = re.findall(r"-?\d{1,3}(?:\.\d{3})*(?:,\d+)?", line)
            valor_pag = valor_match[-1] if valor_match else "N/A"

            # Store the full line and extracted values
            extracted_data.append({
                "line": line,
                "documento": documento,
                "valor_pag": valor_pag
            })

# Close the PDF
doc.close()

# Print the results line by line
for item in extracted_data:
    print(f"Linea: {item['line']}")
    print(f"Documento: {item['documento']}")
    print(f"VALOR PAG: {item['valor_pag']}")
    print("-" * 80)

