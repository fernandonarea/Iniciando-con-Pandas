import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference, PieChart, LineChart

df = pd.read_excel("ventas_pasantes.xlsx")

#TAREA 1: LIMPIEZA DE DATOS

#1. Identifica y rellena los valores faltantes en las columnas Cliente, Producto y Precio_Unitario.
df.isna().sum();
# print(df.isna().sum())

#2. Para Cliente y Producto puedes usar "Desconocido".
df["Cliente"] = df["Cliente"].fillna("Desconocido")
df["Producto"] = df["Producto"].fillna("Desconocido")

#3. Para Precio_Unitario calcula el precio promedio de ese producto y reemplaza los valores faltantes.
df["Precio_Unitario"] = df.groupby("Producto")['Precio_Unitario'].transform(lambda x: x.fillna(x.mean()))

#4. Verifica que no existan registros duplicados por ID_Venta.
df_duplicados = df[df.duplicated(subset=['ID_Venta'])]
print( "\n Duplicados: ", df_duplicados)

#5. Cambia el tipo de datos de la columna Fecha a datetime para poder trabajar con fechas correctamente.
df['Fecha'] = pd.to_datetime(df['Fecha'], dayfirst=True) 


###########################################################################################################

# TAREA 2: Calculos y nuevas columnas

# 1. Crea una nueva columna llamada Total_Venta calculando Cantidad * Precio_Unitario.
df['Total_Venta'] = df['Cantidad'] * df['Precio_Unitario']

# 2. Crea otra columna llamada Mes que extraiga el mes de la columna Fecha.
df['Mes'] = df["Fecha"].dt.month


# 3. Crea un indicador de ventas altas llamado Venta_Alta que sea True si Total_Venta > 1000 y False en caso contrario.
df['Venta_Alta'] = df["Total_Venta"] > 1000

###########################################################################################################

#TAREA 3: ANALISIS BASICO

#1. Calcula:
#Venta mínima, máxima y promedio de Total_Venta.
#Número total de ventas registradas.

df['Total_Venta'].min()
df['Total_Venta'].max()
df['Total_Venta'].mean()
df['Total_Venta'].count()

#2. Agrupa las ventas por Producto y calcula el total vendido de cada producto.
df.groupby('Producto')['Total_Venta'].sum()

#3. Agrupa las ventas por Cliente y calcula el total comprado por cada cliente.
df.groupby('Cliente')['Total_Venta'].sum()

###########################################################################################################

#TAREA 4:
#1. Filtra todas las ventas donde Cantidad > 3.

df_Filtro = df['Cantidad'] > 3
# print(df_Filtro)

#2. Filtra todas las ventas donde Total_Venta > 1500.
df_Filtro2 = df['Total_Venta'] > 1500
# print(df_Filtro2)

#3. Detecta clientes que tengan más de una venta con el mismo producto en la misma fecha (posible duplicado o error).
df_grouped = df.groupby(['Cliente', 'Producto', 'Fecha']).size().reset_index(name='Repeticiones')
df_grouped = df_grouped[df_grouped["Repeticiones"]>1]


###########################################################################################################

# Tarea 5: Visualización de datos

#1. Crea un gráfico de barras mostrando el total vendido por cada Producto.
ventas_producto = df.groupby('Producto')['Total_Venta'].sum()
ventas_producto.plot(kind='bar', figsize=(8, 5), title='Total vendido por producto')
plt.show()

#2. Crea un gráfico de pastel mostrando la participación de ventas por Cliente.
ventas_cliente = df.groupby('Cliente')['Total_Venta'].sum()
ventas_cliente.plot(kind='pie', figsize=(6, 6), title="Participacion en ventas por cliente")
plt.show()

#3. Crea un gráfico de líneas mostrando la evolución de ventas totales por Fecha.
ventas_fecha = df.groupby('Fecha')['Total_Venta'].sum()
ventas_fecha.plot(kind='line', marker='x', figsize=(8, 5), title="Evolucion de ventas totales por fecha")
plt.show()

#############################################################################################################


###########################################################################################################

# Tarea 6: Exportación de resultados

#1. Guarda un Excel limpio con todos los cambios realizados: columnas nuevas, datos rellenados y sin duplicados.

df.to_excel("ventas_reporte.xlsx", index=False)

#2. Guarda un Excel resumen con:

#Total vendido por producto #Total vendido por cliente

total_vendido = df.groupby('Producto')['Total_Venta'].sum().reset_index()
total_cliente = df.groupby('Cliente')['Total_Venta'].sum().reset_index()

#Número de ventas altas
ventas_altas = df[df['Total_Venta']>1000].shape[0]
resumen_altas = pd.DataFrame({"Metrica":["Ventas altas"], "Cantidad: ": [ventas_altas]})

with pd.ExcelWriter('ventas_resumen.xlsx') as writer:
    total_vendido.to_excel(writer, sheet_name="total_vendido", index=False)
    total_cliente.to_excel(writer, sheet_name="total_cliente", index=False)
    resumen_altas.to_excel(writer, sheet_name="Resumen_ventas", index=False)




print("✅ Archivo 'ventas_resumen.xlsx' guardado con éxito.")
