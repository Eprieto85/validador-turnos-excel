# Validador de turnos en Excel (Python)

Revisa la planilla de turnos de la semana, **encuentra los errores antes de que causen problemas** y genera un reporte en Excel listo para usar: estado por colores, calendario por persona y resumen de horas.

![Antes y después](antes_despues.png)

## El problema

Quien arma los turnos a mano en Excel suele encontrarse con:

- personas con **dos turnos que se cruzan** el mismo día,
- turnos seguidos **sin descanso suficiente** (por ejemplo, salir a las 6 a. m. y volver a las 12 m.),
- gente que **se pasa de sus horas semanales**,
- filas con **datos incompletos**, nombres mal escritos o turnos **duplicados**,
- y nadie se da cuenta hasta que alguien no llega o hay que pagar horas extra.

## La solución

El script `validar_turnos.py` lee la planilla y revisa cada turno con 6 reglas:

| Regla | Resultado |
|---|---|
| Fecha, empleado, inicio o fin vacíos | Error |
| Persona que no está en la lista de personal | Error |
| Turno duplicado | Error |
| Choque de horario con otro turno de la misma persona | Error |
| Menos de 10 horas de descanso entre turnos | Alerta |
| Horas de la semana por encima del máximo de la persona | Alerta |

También entiende los **turnos nocturnos** (22:00 a 06:00), corrige mayúsculas y espacios en los nombres, y acepta fechas escritas de distintas formas.

## Lo que entrega (`salida/planilla_turnos_validada.xlsx`)

- **Planilla**: cada turno con su estado (verde OK, amarillo alerta, rojo error) y el motivo. Incluye **listas desplegables** de empleados y sedes, y validación de horas, para seguir llenándola sin errores.
- **Calendario**: vista semanal, una fila por persona y una columna por día.
- **Resumen**: turnos y horas por persona, máximo permitido y horas disponibles (en rojo si se pasa).

Con los datos de ejemplo: 20 turnos revisados → 13 OK, 2 alertas y 5 errores detectados en segundos.

## Cómo usarlo

```bash
pip install pandas openpyxl
python crear_datos_ejemplo.py   # opcional: crea la planilla de prueba
python validar_turnos.py
```

La planilla de entrada (`datos_entrada/turnos_semana.xlsx`) tiene dos hojas:

- **Turnos**: Fecha, Empleado, Inicio, Fin, Sede
- **Empleados**: Nombre, Cargo, Horas máx. semana

## Se puede adaptar a

- Reglas propias de cada empresa (descanso mínimo, horas extra, festivos, turnos por sede).
- Google Sheets, envío automático del reporte por correo o exportación a PDF.
- Asignación de citas o agendas de atención.

## Tecnologías

Python · pandas · openpyxl (formato condicional, validación de datos, listas desplegables)

---

**Autor:** Edisson Prieto Garavito, Tecnólogo en Sistemas. Automatizo tareas repetitivas en Excel y Google Sheets con Python.
[LinkedIn](https://www.linkedin.com/in/eprietog) · [Workana](https://www.workana.com/freelancer/72d1829f1419f9cc81199dea17db5205)

*Los datos de ejemplo son ficticios.* © 2026 Edisson Prieto Garavito. Todos los derechos reservados: ver [LICENSE](LICENSE).
