import pandas as pd
import matplotlib.pyplot as plt


# ============================
# 1. CREAR DATOS DE EJEMPLO (logs simulados)
# ============================
data = {
    "fecha": [
        "2025-08-25 08:10:00", "2025-08-25 09:20:00", "2025-08-25 18:30:00",
        "2025-08-25 22:15:00", "2025-08-25 10:00:00", "2025-08-25 11:45:00",
        "2025-08-25 12:00:00", "2025-08-25 19:30:00"
    ],
    "usuario": ["user1", "user2", "user1", "user3", "user2", "user3", "user1", "user2"],
    "sistema": ["SAP", "SAP", "SAP", "SAP", "SAP", "SAP", "SAP", "SAP"],
    "accion": [
        "login_success", "login_failed", "transaction: F110", "login_success",
        "login_failed", "transaction: SU01", "transaction: FB60", "login_success"
    ]
}

df = pd.DataFrame(data)
df["fecha"] = pd.to_datetime(df["fecha"])

print("\nDatos simulados:")
print(df)

# ============================
# 2. DETECTAR ACCESOS FALLIDOS
# ============================
fallidos = df[df["accion"] == "login_failed"].groupby("usuario").size()
print("\nAccesos fallidos por usuario:")
print(fallidos)

# ============================
# 3. DETECTAR ACCESOS FUERA DE HORARIO (ej: 8h00 - 18h00)
# ============================
df["hora"] = df["fecha"].dt.hour
fuera_horario = df[(df["hora"] < 8) | (df["hora"] > 18)]
print("\nAccesos fuera de horario laboral:")
print(fuera_horario[["usuario", "fecha", "accion"]])

# ============================
# 4. TRANSACCIONES CRÍTICAS
# ============================
transacciones_criticas = ["F110", "SU01", "FB60"]  # pagos, creación usuarios, facturas
df["transaccion"] = df["accion"].apply(lambda x: x.split(": ")[1] if "transaction" in x else None)
criticas = df[df["transaccion"].isin(transacciones_criticas)]
print("\nTransacciones críticas detectadas:")
print(criticas[["usuario", "fecha", "transaccion"]])

# ============================
# 5. REPORTE VISUAL (gráfico de accesos por hora)
# ============================
plt.figure(figsize=(8,4))
df["hora"].value_counts().sort_index().plot(kind="bar")
plt.title("Accesos por hora del día")
plt.xlabel("Hora")
plt.ylabel("Cantidad de accesos")
plt.tight_layout()
plt.show()

# ============================
# 6. EXPORTAR REPORTE
# ============================
with pd.ExcelWriter("reporte_auditoria.xlsx") as writer:
    df.to_excel(writer, sheet_name="Logs", index=False)
    fallidos.to_excel(writer, sheet_name="Accesos Fallidos")
    fuera_horario.to_excel(writer, sheet_name="Fuera Horario", index=False)
    criticas.to_excel(writer, sheet_name="Transacciones Críticas", index=False)

print("\n✅ Reporte generado: reporte_auditoria.xlsx")
