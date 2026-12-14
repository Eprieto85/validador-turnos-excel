"""Genera datos de ejemplo (ficticios) para probar el validador de turnos."""
import pandas as pd

empleados = pd.DataFrame({
    "Nombre": ["Ana Ruiz", "Carlos Peña", "Luisa Gómez", "Jorge Díaz", "Marta Silva", "Pedro Rojas"],
    "Cargo": ["Recepción", "Recepción", "Atención", "Seguridad", "Atención", "Seguridad"],
    "Horas máx. semana": [48, 48, 40, 48, 40, 48],
})

# Turnos de la semana 14-20 dic 2026, con errores típicos a propósito
t = [
    ("14/12/2026", "Ana Ruiz", "06:00", "14:00", "Centro"),
    ("14/12/2026", "carlos peña ", "14:00", "22:00", "Centro"),
    ("14/12/2026", "Jorge Díaz", "22:00", "06:00", "Norte"),       # turno nocturno
    ("15/12/2026", "Jorge Díaz", "12:00", "20:00", "Norte"),       # descansa solo 6 h
    ("15/12/2026", "Ana Ruiz", "06:00", "14:00", "Centro"),
    ("15/12/2026", "Ana Ruiz", "13:00", "18:00", "Norte"),         # choque de horario
    ("15/12/2026", "Luisa Gómez", "08:00", "17:00", "Centro"),
    ("16/12/2026", "Marta Silva", "08:00", "", "Norte"),           # falta hora fin
    ("16/12/2026", "Pedro Rojas", "22:00", "06:00", "Centro"),
    ("16/12/2026", "Sofía León", "08:00", "16:00", "Centro"),       # no está en la lista
    ("2026-12-17", "Luisa Gómez", "08:00", "18:00", "Centro"),
    ("17/12/2026", "Carlos Peña", "14:00", "22:00", "Centro"),
    ("17/12/2026", "Carlos Peña", "14:00", "22:00", "Centro"),    # duplicado
    ("18/12/2026", "Luisa Gómez", "07:00", "19:00", "Norte"),
    ("18/12/2026", "Ana Ruiz", "06:00", "18:00", "Centro"),
    ("19/12/2026", "Luisa Gómez", "07:00", "19:00", "Norte"),       # supera 40 h
    ("19/12/2026", "", "10:00", "18:00", "Norte"),                 # sin empleado
    ("19/12/2026", "Marta Silva", "08:00", "16:00", "Norte"),
    ("20/12/2026", "Pedro Rojas", "22:00", "06:00", "Centro"),
    ("20/12/2026", "Ana Ruiz", "06:00", "14:00", "Centro"),
]
turnos = pd.DataFrame(t, columns=["Fecha", "Empleado", "Inicio", "Fin", "Sede"])

with pd.ExcelWriter("datos_entrada/turnos_semana.xlsx") as w:
    turnos.to_excel(w, sheet_name="Turnos", index=False)
    empleados.to_excel(w, sheet_name="Empleados", index=False)
print("Datos de ejemplo creados en datos_entrada/turnos_semana.xlsx")
