# Create XLSX from provided JSON-like data

from openpyxl import Workbook

wb = Workbook()
ws = wb.active
ws.title = "Relatorio Envios"

# Headers
headers = ["Convenio", "ID Lote", "Data Envio", "Total", "Falhas",
           "ID Resultado", "Nome", "Email", "Sucesso", "Motivo", "Timestamp"]
ws.append(headers)

# Dados: Cole aqui os dados JSON
lotes = [

]

# Populate rows
for lote in lotes:
    for r in lote["resultados"]:
        ws.append([
            lote["convenio"], lote["id"], lote["dataEnvio"],
            lote["totalResultados"], lote["contagemFalhas"],
            r["id"], r["nome"], r["email"], r["sucesso"], r.get("motivo", ""), r["timestamp"]
        ])

file_path = "relatorio_envios.xlsx"
wb.save(file_path)

file_path