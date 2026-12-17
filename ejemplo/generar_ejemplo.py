"""
Genera ejemplo/registro-ventas-ejemplo.xlsx con el mismo formato que el
"Registro de Ventas" de SieWeb Tesorería, pero con datos 100% inventados
para un colegio ficticio ("Colegio San Martín de Prueba").

Uso:  python3 ejemplo/generar_ejemplo.py
Requiere: pip install openpyxl
"""
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

random.seed(2026)

SALIDA = Path(__file__).with_name("registro-ventas-ejemplo.xlsx")
FIN = date(2026, 12, 16)  # último día del reporte
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic"]

# --- Familias inventadas -----------------------------------------------
APELLIDOS = [
    "QUISPE", "MAMANI", "FLORES", "ROJAS", "VARGAS", "CASTRO", "MENDOZA", "RAMOS",
    "TORRES", "SALAZAR", "PAREDES", "CHÁVEZ", "GUTIÉRREZ", "HUAMÁN", "ESPINOZA",
    "NÚÑEZ", "VEGA", "CÁRDENAS", "MORALES", "SILVA", "ARIAS", "PALOMINO", "VILLANUEVA",
    "CAMPOS", "MEDINA", "AGUILAR", "LOZANO", "OCHOA", "BENITES", "ZEVALLOS", "PINEDO",
    "CORNEJO", "SOTOMAYOR", "ALVARADO", "REQUENA", "TELLO", "IBARRA", "LLERENA",
]
NOMBRES = [
    "ANA", "LUIS", "CARMEN", "JORGE", "ROSA", "MIGUEL", "LUCÍA", "CARLOS", "PATRICIA",
    "JOSÉ", "ELENA", "RICARDO", "SOFÍA", "MARTÍN", "VERÓNICA", "RAÚL", "CLAUDIA",
    "FERNANDO", "GABRIELA", "OSCAR", "MÓNICA", "ALBERTO", "SILVIA", "HUGO", "PAOLA",
    "VÍCTOR", "DIANA", "ERNESTO", "KARINA", "WALTER", "LILIANA", "CÉSAR", "NATALIA",
]

familias = []
usados = set()
while len(familias) < 130:
    nombre = f"{random.choice(APELLIDOS)} {random.choice(APELLIDOS)}, {random.choice(NOMBRES)}"
    if nombre in usados:
        continue
    usados.add(nombre)
    i = len(familias) + 1
    pension = random.choice([1850.0, 1950.0, 2000.0, 2000.0, 2100.0, 2250.0])
    familias.append({
        "codigo": f"{20260000 + i * 7:08d}",
        "cliente": nombre,
        "pension": pension,
        "hijos": 2 if random.random() < 0.06 else 1,
        "anual": random.random() < 0.08,          # paga la pensión anual
        "nueva": random.random() < 0.18,          # familia nueva: cuota de ingreso
        "planilla": random.random() < 0.05,       # hijo de trabajador
        "factura": random.random() < 0.04,        # pide factura
        "forma_pref": random.choices(
            ["Recaudación", "PagoEfectivo", "Tarjeta", "Cuenta Corriente", "Efectivo", "Cheque"],
            weights=[50, 18, 12, 10, 7, 3])[0],
    })

comprobantes = []  # cada uno: dict


def fecha_pago_para(emision, fam):
    """Fecha de pago: igual o unos días después de la emisión (a veces vacía)."""
    if random.random() < 0.03:
        return None  # sin fecha de pago (se usará la fecha de emisión)
    fp = emision + timedelta(days=random.choice([0, 0, 0, 1, 2, 3, 5, 8]))
    return min(fp, FIN)


def forma_y_canal(fam):
    forma = "Descuento Planilla" if fam["planilla"] else fam["forma_pref"]
    if random.random() < 0.15 and not fam["planilla"]:
        forma = random.choice(["Recaudación", "PagoEfectivo", "Tarjeta", "Efectivo"])
    if forma == "Recaudación":
        canal = random.choices(["01-BCP", "02-BCP", "03-BCP"], weights=[60, 25, 15])[0]
    elif forma == "PagoEfectivo":
        canal = "06-PEFECTIVO"
    else:
        canal = ""
    return forma, canal


def agregar(fam, emision, concepto, monto, venc):
    if emision > FIN:
        return
    forma, canal = forma_y_canal(fam)
    comprobantes.append({
        "emision": emision,
        "tipo": "01" if fam["factura"] else "03",
        "serie": "F001" if fam["factura"] else random.choices(["B001", "B002"], weights=[75, 25])[0],
        "fam": fam,
        "pago": fecha_pago_para(emision, fam),
        "forma": forma,
        "canal": canal,
        "concepto": concepto,
        "venc": venc,
        "monto": round(monto, 2),
    })


def dia_en(anio, mes, d1, d2):
    import calendar
    ultimo = calendar.monthrange(anio, mes)[1]
    return date(anio, mes, min(random.randint(d1, d2), ultimo))


def fin_de_mes(anio, mes):
    import calendar
    return date(anio, mes, calendar.monthrange(anio, mes)[1])


for fam in familias:
    for hijo in range(fam["hijos"]):
        # Pensión de diciembre 2025 pagada en enero 2026 (algunas familias)
        if random.random() < 0.3 and hijo == 0:
            agregar(fam, dia_en(2026, 1, 3, 20), "PENSIÓN Dic 2025", fam["pension"], date(2025, 12, 31))

        # Matrícula (enero o febrero)
        mes_mat = random.choice([1, 1, 2])
        matricula = fam["pension"] * 0.9
        agregar(fam, dia_en(2026, mes_mat, 5, 27), "MATRÍCULA Ene 2026", matricula, date(2026, 2, 28))

        if fam["anual"]:
            agregar(fam, dia_en(2026, 2, 1, 25), "PENSIÓN ANUAL Ene 2026",
                    fam["pension"] * 10 * 0.95, date(2026, 3, 15))
            continue

        # Pensiones de marzo a diciembre, a veces varias en un mismo comprobante
        mes = 3
        while mes <= 12:
            n = random.choices([1, 2, 3], weights=[30, 35, 35])[0]
            n = min(n, 13 - mes)
            conceptos = ",".join(f"PENSIÓN {MESES[m - 1]} 2026" for m in range(mes, mes + n))
            # Se paga normalmente en el mismo mes (o a fin del mes anterior)
            if random.random() < 0.15:
                emision = dia_en(2026, mes - 1, 25, 31) if mes > 1 else dia_en(2026, mes, 1, 5)
            else:
                emision = dia_en(2026, mes, 1, 28)
            agregar(fam, emision, conceptos, fam["pension"] * n, fin_de_mes(2026, mes))
            mes += n

    # Cuota de ingreso (familias nuevas)
    if fam["nueva"]:
        if random.random() < 0.6:
            mes_ref = random.choice(["Oct 2025", "Nov 2025", "Dic 2025"])
            agregar(fam, dia_en(2026, 1, 5, 25), f"CUOTA DE INGRESO {mes_ref}", 3500.0, date(2026, 1, 31))
        else:
            for k, m in enumerate(range(1, 6)):
                agregar(fam, dia_en(2026, m, 5, 25), "CUOTA DE INGRESO FRACCIONADA Jun 2025",
                        700.0, fin_de_mes(2026, m))

# Notas de crédito: anulan total o parcialmente algunos comprobantes
notas = []
candidatos = [c for c in comprobantes if c["tipo"] == "03" and c["emision"] < date(2026, 12, 1)]
for orig in random.sample(candidatos, 22):
    total = random.random() < 0.5
    monto = orig["monto"] if total else round(orig["monto"] * random.choice([0.1, 0.2, 0.5]), 2)
    emision = min(orig["emision"] + timedelta(days=random.randint(2, 20)), FIN)
    notas.append({
        "emision": emision,
        "tipo": "07",
        "serie": "BC01",
        "fam": orig["fam"],
        "pago": None,
        "forma": "",
        "canal": "",
        "concepto": orig["concepto"].split(",")[0],
        "venc": None,
        "monto": -monto,
        "ref": orig,
    })
comprobantes.extend(notas)

# Numeración por serie, en orden de fecha
por_serie = {}
for c in sorted(comprobantes, key=lambda c: (c["emision"], c["fam"]["codigo"])):
    por_serie.setdefault(c["serie"], []).append(c)
inicio = {"B001": 10421, "B002": 3310, "F001": 512, "BC01": 88}
for serie, lista in por_serie.items():
    for k, c in enumerate(lista):
        c["numero"] = f"{inicio[serie] + k:08d}"

# --- Escribir el Excel con el formato de SieWeb ------------------------
wb = Workbook()
ws = wb.active
ws.title = "Registro de Ventas"
negrita = Font(bold=True)
FMT_FECHA = "dd/mm/yyyy"
FMT_NUM = "#,##0.00"

ws["B1"] = "COLEGIO SAN MARTÍN DE PRUEBA"
ws["B2"] = "SIEWEB Tesorería"
ws["B3"] = "Usuario: ADMINISTRADOR"
ws["B4"] = "REGISTRO DE VENTAS"
ws["B5"] = "DEL 01/01/2026 AL 16/12/2026"
for r in range(1, 6):
    ws.cell(r, 2).font = negrita

titulos = {
    2: "FECHA EMISIÓN", 3: "TIPO DE DOC", 4: "COMPROBANTE DE", 6: "CODIGO", 7: "CLIENTE",
    8: "FECHA PAGO", 9: "FORMA DE PAGO", 10: "CANAL DE PAGO", 11: "T.C.", 12: "CONCEPTO",
    13: "F. VENC.", 14: "BASE IMPONIBLE", 15: "IMPORTE INAFECTO", 16: "IGV",
    17: "IMPORTE TOTAL", 18: "REFERENCIA",
}
for col, t in titulos.items():
    c = ws.cell(6, col, t)
    c.font = negrita
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.merge_cells(start_row=6, start_column=4, end_row=6, end_column=5)
ws.merge_cells(start_row=6, start_column=18, end_row=6, end_column=21)
for col, t in {4: "SERIE", 5: "NÚMERO", 18: "FECHA", 19: "T/D", 20: "SERIE", 21: "NÚMERO"}.items():
    c = ws.cell(7, col, t)
    c.font = negrita
    c.alignment = Alignment(horizontal="center")

fila = 8
gran_total = [0.0, 0.0, 0.0, 0.0]
for serie in sorted(por_serie):
    lista = por_serie[serie]
    ws.cell(fila, 2, "Serie:").font = negrita
    ws.cell(fila, 3, serie).font = negrita
    fila += 1
    sub = [0.0, 0.0, 0.0, 0.0]
    for c in lista:
        ws.cell(fila, 2, c["emision"]).number_format = FMT_FECHA
        ws.cell(fila, 3, c["tipo"])
        ws.cell(fila, 4, c["serie"])
        ws.cell(fila, 5, c["numero"])
        ws.cell(fila, 6, c["fam"]["codigo"])
        ws.cell(fila, 7, c["fam"]["cliente"])
        if c["pago"]:
            ws.cell(fila, 8, c["pago"]).number_format = FMT_FECHA
        ws.cell(fila, 9, c["forma"] or None)
        ws.cell(fila, 10, c["canal"] or None)
        ws.cell(fila, 12, c["concepto"])
        if c["venc"]:
            ws.cell(fila, 13, c["venc"]).number_format = FMT_FECHA
        montos = [0.0, c["monto"], 0.0, c["monto"]]
        for k, v in enumerate(montos):
            ws.cell(fila, 14 + k, v).number_format = FMT_NUM
            sub[k] += v
        if c.get("ref"):
            o = c["ref"]
            ws.cell(fila, 18, o["emision"]).number_format = FMT_FECHA
            ws.cell(fila, 19, o["tipo"])
            ws.cell(fila, 20, o["serie"])
            ws.cell(fila, 21, o["numero"])
        fila += 1
    ws.cell(fila, 2, "Total de Documentos:").font = negrita
    ws.cell(fila, 3, len(lista)).font = negrita
    for k, v in enumerate(sub):
        cel = ws.cell(fila, 14 + k, round(v, 2))
        cel.number_format = FMT_NUM
        cel.font = negrita
        gran_total[k] += v
    fila += 2

ws.cell(fila, 2, "Total Pagos:").font = negrita
for k, v in enumerate(gran_total):
    cel = ws.cell(fila, 14 + k, round(v, 2))
    cel.number_format = FMT_NUM
    cel.font = negrita

anchos = {"A": 3, "B": 12, "C": 8, "D": 7, "E": 11, "F": 11, "G": 34, "H": 12, "I": 18,
          "J": 14, "K": 6, "L": 48, "M": 12, "N": 12, "O": 14, "P": 8, "Q": 14,
          "R": 12, "S": 5, "T": 7, "U": 11}
for col, w in anchos.items():
    ws.column_dimensions[col].width = w

wb.save(SALIDA)
print(f"Guardado {SALIDA}")
print(f"Comprobantes: {len(comprobantes)}  (notas de crédito: {len(notas)})")
print(f"Clientes: {len({c['fam']['cliente'] for c in comprobantes})}")
print(f"Total: S/ {gran_total[3]:,.2f}")
