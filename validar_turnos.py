"""
Validador y planificador de turnos en Excel (Python + pandas + openpyxl)
Autor: Edisson Prieto Garavito

Lee la planilla de turnos de la semana, detecta errores y genera un
reporte en Excel con:
  - Planilla validada con estado por colores (OK / Alerta / Error)
  - Calendario semanal por persona
  - Resumen de horas por persona contra su máximo semanal
  - Listas desplegables para seguir llenando la planilla sin errores

Reglas que revisa:
  1. Campos vacíos (fecha, empleado, inicio o fin)
  2. Empleado que no está en la lista de personal
  3. Turnos duplicados
  4. Choque de horario (dos turnos de la misma persona que se cruzan)
  5. Descanso menor a 10 horas entre turnos
  6. Horas de la semana por encima del máximo de cada persona
"""
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

ENTRADA = Path("datos_entrada/turnos_semana.xlsx")
SALIDA = Path("salida/planilla_turnos_validada.xlsx")
DESCANSO_MIN_H = 10

VERDE, AMARILLO, ROJO = "C6EFCE", "FFEB9C", "FFC7CE"
AZUL = "1F4E79"


def leer():
    turnos = pd.read_excel(ENTRADA, sheet_name="Turnos", dtype=str)
    empleados = pd.read_excel(ENTRADA, sheet_name="Empleados")
    return turnos, empleados


def limpiar(turnos, empleados):
    df = turnos.copy().fillna("")
    for c in df.columns:
        df[c] = df[c].astype(str).str.strip()
    # Nombres con mayúsculas uniformes ("carlos peña " -> "Carlos Peña")
    df["Empleado"] = df["Empleado"].str.title()
    df["Fecha"] = pd.to_datetime(df["Fecha"], dayfirst=True, format="mixed", errors="coerce")
    df["Fila original"] = df.index + 2
    df["Estado"] = "OK"
    df["Observación"] = ""

    def marcar(idx, estado, texto):
        actual = df.at[idx, "Estado"]
        if estado == "Error" or actual == "OK":
            df.at[idx, "Estado"] = estado
        sep = "; " if df.at[idx, "Observación"] else ""
        df.at[idx, "Observación"] += sep + texto

    # 1. Campos vacíos
    for i, r in df.iterrows():
        faltan = [c for c in ["Empleado", "Inicio", "Fin"] if r[c] == ""]
        if pd.isna(r["Fecha"]):
            faltan.insert(0, "Fecha")
        if faltan:
            marcar(i, "Error", "Falta: " + ", ".join(faltan))

    # Horas de inicio y fin como fecha-hora (turno nocturno pasa al día siguiente)
    def a_datetime(fecha, hora):
        if pd.isna(fecha) or hora == "":
            return pd.NaT
        return pd.to_datetime(f"{fecha:%Y-%m-%d} {hora}", errors="coerce")

    df["Inicio_dt"] = [a_datetime(f, h) for f, h in zip(df["Fecha"], df["Inicio"])]
    df["Fin_dt"] = [a_datetime(f, h) for f, h in zip(df["Fecha"], df["Fin"])]
    nocturno = df["Fin_dt"] <= df["Inicio_dt"]
    df.loc[nocturno, "Fin_dt"] += pd.Timedelta(days=1)
    df["Horas"] = ((df["Fin_dt"] - df["Inicio_dt"]).dt.total_seconds() / 3600).round(2)

    # 2. Empleado desconocido
    lista = set(empleados["Nombre"].str.title())
    for i, r in df.iterrows():
        if r["Empleado"] and r["Empleado"] not in lista:
            marcar(i, "Error", "No está en la lista de personal")

    # 3. Duplicados
    clave = ["Fecha", "Empleado", "Inicio", "Fin", "Sede"]
    dup = df.duplicated(subset=clave, keep="first")
    for i in df[dup].index:
        marcar(i, "Error", "Turno duplicado")

    # 4 y 5. Choques y descanso, por persona en orden de hora
    validos = df[~dup & df["Inicio_dt"].notna() & df["Fin_dt"].notna() & (df["Empleado"] != "")]
    for _, grupo in validos.sort_values("Inicio_dt").groupby("Empleado"):
        filas = list(grupo.itertuples())
        for a, b in zip(filas, filas[1:]):
            if b.Inicio_dt < a.Fin_dt:
                marcar(b.Index, "Error", f"Choca con el turno de {a.Inicio}-{a.Fin}")
            else:
                descanso = (b.Inicio_dt - a.Fin_dt).total_seconds() / 3600
                if descanso < DESCANSO_MIN_H:
                    marcar(b.Index, "Alerta", f"Solo {descanso:.0f} h de descanso")

    # 6. Horas semanales por persona
    maximos = dict(zip(empleados["Nombre"].str.title(), empleados["Horas máx. semana"]))
    sin_error = validos[df.loc[validos.index, "Estado"] != "Error"]
    horas = sin_error.groupby("Empleado")["Horas"].sum()
    for persona, total in horas.items():
        tope = maximos.get(persona)
        if tope and total > tope:
            ultima = sin_error[sin_error["Empleado"] == persona].sort_values("Inicio_dt").index[-1]
            marcar(ultima, "Alerta", f"Semana con {total:.0f} h (máx. {tope} h)")

    return df.drop(columns=["Inicio_dt", "Fin_dt"]), validos, maximos


DIAS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]


def dia(fecha):
    return f"{DIAS[fecha.weekday()]} {fecha:%d}"


def resumen(df, validos, empleados, maximos):
    buenos = df[(df["Estado"] != "Error") & df["Horas"].notna()]
    horas = buenos.groupby("Empleado")["Horas"].sum()
    turnos = buenos.groupby("Empleado").size()
    res = pd.DataFrame({"Empleado": empleados["Nombre"].str.title(), "Cargo": empleados["Cargo"]})
    res["Turnos"] = res["Empleado"].map(turnos).fillna(0).astype(int)
    res["Horas"] = res["Empleado"].map(horas).fillna(0)
    res["Máximo"] = res["Empleado"].map(maximos)
    res["Disponible"] = res["Máximo"] - res["Horas"]

    dias = pd.date_range(df["Fecha"].min(), df["Fecha"].max())
    cal = pd.DataFrame(index=sorted(set(empleados["Nombre"].str.title())),
                       columns=[dia(d) for d in dias]).fillna("")
    ok = df[(df["Estado"] != "Error") & df["Fecha"].notna() & df["Empleado"].isin(cal.index)]
    for _, r in ok.iterrows():
        col = dia(r["Fecha"])
        txt = f"{r['Inicio']}-{r['Fin']} {r['Sede']}"
        cal.at[r["Empleado"], col] = (cal.at[r["Empleado"], col] + "\n" + txt).strip()
    return res, cal


def guardar(df, res, cal, empleados):
    SALIDA.parent.mkdir(exist_ok=True)
    planilla = df[["Fila original", "Fecha", "Empleado", "Inicio", "Fin", "Sede", "Horas", "Estado", "Observación"]]
    with pd.ExcelWriter(SALIDA, engine="openpyxl") as w:
        planilla.to_excel(w, sheet_name="Planilla", index=False)
        cal.to_excel(w, sheet_name="Calendario", index_label="Empleado")
        res.to_excel(w, sheet_name="Resumen", index=False)
        empleados.to_excel(w, sheet_name="Listas", index=False)


def dar_formato():
    wb = load_workbook(SALIDA)
    borde = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=AZUL)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ws.columns:
            largo = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(12, largo + 2), 45)
        ws.freeze_panes = "A2"

    # Planilla: colores por estado y listas desplegables
    ws = wb["Planilla"]
    n = ws.max_row
    for fila in ws.iter_rows(min_row=2, max_row=n):
        for c in fila:
            c.border = borde
        fila[1].number_format = "DD/MM/YYYY"
    for texto, color in [("OK", VERDE), ("Alerta", AMARILLO), ("Error", ROJO)]:
        ws.conditional_formatting.add(f"H2:H{n + 200}", CellIsRule(
            operator="equal", formula=[f'"{texto}"'], fill=PatternFill("solid", fgColor=color)))
    n_emp = wb["Listas"].max_row
    dv_emp = DataValidation(type="list", formula1=f"=Listas!$A$2:$A${n_emp}", allow_blank=False,
                            error="Elija un empleado de la lista", showErrorMessage=True)
    dv_sede = DataValidation(type="list", formula1='"Centro,Norte"', showErrorMessage=True)
    dv_hora = DataValidation(type="custom", formula1="=ISNUMBER(TIMEVALUE(D2))",
                             error="Use formato HH:MM", showErrorMessage=True)
    for dv, rango in [(dv_emp, f"C2:C{n + 200}"), (dv_sede, f"F2:F{n + 200}"), (dv_hora, f"D2:E{n + 200}")]:
        ws.add_data_validation(dv)
        dv.add(rango)
    ws.auto_filter.ref = f"A1:I{n}"

    # Calendario: celdas con varias líneas
    ws = wb["Calendario"]
    for col in ws.iter_cols(min_col=2):
        ws.column_dimensions[col[0].column_letter].width = 18
    for fila in ws.iter_rows(min_row=2):
        for c in fila:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = borde
            if c.column > 1 and c.value:
                c.fill = PatternFill("solid", fgColor="DDEBF7")

    # Resumen: rojo si se pasa del máximo
    ws = wb["Resumen"]
    ws.conditional_formatting.add(f"F2:F{ws.max_row}", CellIsRule(
        operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=ROJO)))
    wb.save(SALIDA)


def main():
    turnos, empleados = leer()
    df, validos, maximos = limpiar(turnos, empleados)
    res, cal = resumen(df, validos, empleados, maximos)
    guardar(df, res, cal, empleados)
    dar_formato()
    c = df["Estado"].value_counts()
    print(f"Turnos revisados: {len(df)}")
    print(f"OK: {c.get('OK', 0)} | Alertas: {c.get('Alerta', 0)} | Errores: {c.get('Error', 0)}")
    print(f"Reporte guardado en {SALIDA}")


if __name__ == "__main__":
    main()
