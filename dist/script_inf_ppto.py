# -*- coding: utf-8 -*-
"""
Created on Tue Jul 29 23:43:27 2025

@author: benja
"""

import pandas as pd

# Configuración de vista previa del Dataset
pd.set_option('display.max_columns', None)

# Función que recibe archivo y realiza el formateo de la información --------
def procesamiento(ruta):    
    df = pd.read_excel(ruta, header = 17)
    
    # Extraer información del periodo
    listaInformacion = []
    for i in df.columns:
        if str(i).startswith('Información'):
            listaInformacion.append(i)
    
    df = pd.read_excel(ruta, header = 18)
    
    # Cambiar de posición laa descripción del último registro
    df.iloc[-1,0], df.iloc[-1,1] = None, df.iloc[-1,0]
    
    # Eliminar columnas vacías
    for i in df.columns:
        if df[i].isnull().all():
            df.drop(columns = [i], inplace=True)
    df = df.reset_index(drop=True)
    
    # Eliminar filas vacías - Condición: eliminar si 'Real' es NaN y 'Cuenta' NO comienza con "Centro de Costos"
    condicion = (~df['Cuenta'].astype(str).str.startswith("Centro de Costos")) & (df['Real'].isna())
    df = df[~condicion]
    df = df.reset_index(drop=True)
    
    # Generar Columna con Centro de Costo 
    df['Centro de Costo'] = ''
    
    # Lista de Centros de Costo
    listaCc = []
    for i in df['Cuenta']:
        if str(i).startswith('Centro de Costos'):
            listaCc.append(i)
            
    # Lista de índices de Centros de Costo
    indexCc = []
    for i in listaCc:
        indice = df[df['Cuenta'] == i].index[0]
        indexCc.append(indice)
        
    # Insertar Centros de Costos correspondientes
    for i in range(len(listaCc)):
        try:
            inicioIndice = indexCc[i]
            finalIndice = indexCc[i+1]
            centroCosto = listaCc[i]
            df.loc[inicioIndice:finalIndice,'Centro de Costo'] = centroCosto
        except IndexError:
            df.loc[inicioIndice:,'Centro de Costo'] = centroCosto
    
    df.iloc[-1, df.columns.get_loc('Centro de Costo')] = ''
    
    # Eliminar filas de referencia de Centro de Costo
    condicion = (df['Cuenta'].astype(str).str.startswith("Centro de Costos"))
    df = df[~condicion]
    
    # Insertar información de periodos
    nueva_fila = pd.DataFrame([{
        'Cuenta': None,
        'Descripción': None,
        'Presupuesto':None,
        'Real': listaInformacion[0],
        'Desviación': None,
        '% Desv.': None,
        'Presupuesto.1': None,
        'Real.1': listaInformacion[1],
        'Desviación.1': None,
        '% Desv..1': None,
        'Centro de Costo': None
    }])
    
    # Eliminar registros sin descripción (registros de agregación)
    condicion = (df['Cuenta'].isna())
    df = df[~condicion]
    df = df.reset_index(drop=True)
    
    # Se ordenan los encabezados para incluir la información
    df = pd.concat([nueva_fila, df], ignore_index=True)
    df.columns, df.iloc[0] = df.iloc[0], df.columns
    
    # info y creación de Excel
    #df.info()
    #df.to_excel('inf_ppto_final.xlsx', index=False)
    #print('Excel generado con éxito.')
    return df

#%%
# Desarrollo Interfaz tkinter --------------------------------------

import tkinter as tk
from tkinter import filedialog, messagebox
import os

# Variables globales para almacenar rutas
ruta_entrada = None
ruta_salida = None
df = None

# Función para seleccionar archivo de entrada
def seleccionar_archivo():
    global ruta_entrada, df
    ruta_entrada = filedialog.askopenfilename(
        title="Seleccionar archivo Excel",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")]
    )
    if ruta_entrada:
        archivo_label.config(text=os.path.basename(ruta_entrada))
        try:
            df = pd.read_excel(ruta_entrada)
            messagebox.showinfo("Éxito", "Archivo cargado correctamente.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el archivo.\n{e}")
            df = None
    else:
        archivo_label.config(text="No se ha seleccionado archivo.")

# Función para seleccionar archivo de salida
def seleccionar_destino():
    global ruta_salida
    ruta_salida = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Archivo Excel", "*.xlsx")],
        title="Guardar archivo como"
    )
    if ruta_salida:
        destino_label.config(text=os.path.basename(ruta_salida))
    else:
        destino_label.config(text="No se ha definido salida.")

# Función de procesamiento de ejemplo
def procesar_datos():
    global df, ruta_salida
    if df is None:
        messagebox.showwarning("Advertencia", "No hay archivo cargado.")
        return
    if not ruta_salida:
        messagebox.showwarning("Advertencia", "No se ha definido archivo de salida.")
        return

    try:
        df_final = procesamiento(ruta_entrada)
        
        # Guardar archivo
        df_final.to_excel(ruta_salida, index=False)
        messagebox.showinfo("Éxito", f"Archivo guardado en:\n{ruta_salida}")
    except Exception as e:
        messagebox.showerror("Error", f"Error al procesar o guardar el archivo.\n{e}")

# Crear ventana
ventana = tk.Tk()
ventana.title("Cargar y procesar archivo Excel")
ventana.geometry("400x300")

# Botón para cargar archivo
tk.Button(ventana, text="Seleccionar archivo Excel", command=seleccionar_archivo).pack(pady=20)
archivo_label = tk.Label(ventana, text="No se ha seleccionado archivo.")
archivo_label.pack()

# Botón para elegir destino
tk.Button(ventana, text="Seleccionar archivo de salida", command=seleccionar_destino).pack(pady=20)
destino_label = tk.Label(ventana, text="No se ha definido salida.")
destino_label.pack()

# Botón para procesar datos
tk.Button(ventana, text="Procesar y guardar archivo", command=procesar_datos).pack(pady=20)

# Iniciar la ventana
ventana.mainloop()

