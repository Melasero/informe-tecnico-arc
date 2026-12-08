"""Genera parque-de-equipos.xlsm para el generador de informes ARC.

Lee la hoja "PLAN MANTENIMIENTO" de SISTEMA_CONTROL_NUEVO.xlsm y escribe la hoja
"PARQUE DE EQUIPOS" con las columnas que espera la página:
COD INTERNO, CHASIS, PLACA, MODELO, EQUIPO, MARCA, AÑO, Contrato_Gold.

Uso:
    python tools/generar_parque_equipos.py [ruta_sistema_control.xlsm]

Después de generarlo, sube el cambio a GitHub (git add / commit / push).
"""
import re
import sys
import warnings
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

warnings.filterwarnings("ignore")

ORIGEN_DEFECTO = Path(r"C:\Users\Vince\Dropbox\PROYECTO ARC ANDACHAHUA\SISTEMA_CONTROL_NUEVO.xlsm")
SALIDA = Path(__file__).resolve().parent.parent / "parque-de-equipos.xlsm"

# Modelo por marca/tipo de equipo. Los volquetes Volvo de ARC son FMX MAX 540 6X4R.
MODELO_VOLQUETE_VOLVO = "FMX MAX 540 6X4 R"

# Equipos que están en la flota (SOAT / equipos.json) pero no en PLAN MANTENIMIENTO.
EXTRAS = [
    {"codigo": "ARC-002", "equipo": "VOLQUETE", "marca": "VOLVO", "anio": "", "chasis": "", "placa": "BXM-767"},
]


def limpiar_chasis(valor: str) -> str:
    v = str(valor or "").strip().upper()
    # Un VIN no puede contener la letra O: es un 0 mal digitado.
    if len(v) == 17:
        v = v.replace("O", "0")
    return v


def leer_equipos(origen: Path):
    wb = openpyxl.load_workbook(origen, read_only=True, data_only=True)
    ws = wb["PLAN MANTENIMIENTO"]
    filas = list(ws.iter_rows(min_row=1, max_row=200, values_only=True))
    wb.close()

    idx_enc = next(i for i, f in enumerate(filas) if any(str(v).strip() == "COD SAP" for v in f if v))
    enc = [str(v).strip() if v else "" for v in filas[idx_enc]]
    col = {n: enc.index(n) for n in ("COD SAP", "EQUIPO", "MARCA", "AÑO", "CHASIS", "PLACA")}

    equipos = {}
    for f in filas[idx_enc + 1:]:
        codigo = str(f[col["COD SAP"]] or "").strip().upper()
        if not re.fullmatch(r"[A-Z]+-?\d+", codigo):
            continue  # filas vacías o "RETRO POR LLEGAR"
        anio = f[col["AÑO"]]
        equipos[codigo] = {
            "codigo": codigo,
            "equipo": str(f[col["EQUIPO"]] or "").strip().upper(),
            "marca": str(f[col["MARCA"]] or "").strip().upper(),
            "anio": str(anio.year) if hasattr(anio, "year") else str(anio or "").strip(),
            "chasis": limpiar_chasis(f[col["CHASIS"]]),
            "placa": str(f[col["PLACA"]] or "").strip().upper(),
        }
    for e in EXTRAS:
        equipos.setdefault(e["codigo"], e)
    return sorted(equipos.values(), key=lambda e: e["codigo"])


def modelo_de(e) -> str:
    if e["marca"] == "VOLVO" and e["equipo"] == "VOLQUETE":
        return MODELO_VOLQUETE_VOLVO
    return e["marca"]


def escribir(equipos, salida: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PARQUE DE EQUIPOS"
    enc = ["COD INTERNO", "CHASIS", "PLACA", "MODELO", "EQUIPO", "MARCA", "AÑO", "Contrato_Gold"]
    ws.append(enc)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
    for e in equipos:
        ws.append([e["codigo"], e["chasis"], e["placa"], modelo_de(e), e["equipo"], e["marca"], e["anio"], "ACTIVO"])
    for letra, ancho in zip("ABCDEFGH", (14, 22, 10, 22, 18, 14, 8, 14)):
        ws.column_dimensions[letra].width = ancho
    wb.save(salida)


if __name__ == "__main__":
    origen = Path(sys.argv[1]) if len(sys.argv) > 1 else ORIGEN_DEFECTO
    eqs = leer_equipos(origen)
    escribir(eqs, SALIDA)
    print(f"{len(eqs)} equipos escritos en {SALIDA}")
    for e in eqs:
        print(f"  {e['codigo']:8} {e['placa']:8} {e['chasis']:18} {modelo_de(e)} / {e['equipo']}")
