
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
import csv

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError:
    Workbook = None

inventario = {}
serie_original_modificar = None
contador_id = 1

ARCHIVO_DB = os.path.join(os.path.dirname(os.path.abspath(__file__)), "inventario.json")


def guardar_datos():

    datos = {
        "inventario": inventario,
        "contador_id": contador_id
    }

    with open(ARCHIVO_DB, "w", encoding="utf-8") as archivo:
        json.dump(datos, archivo, indent=4)


def guardar_datos_manual():

    guardar_datos()
    messagebox.showinfo("Guardado", "Información guardada correctamente")


def cerrar_programa():

    guardar_datos()
    ventana.destroy()


def cargar_datos():

    global inventario, contador_id

    if os.path.exists(ARCHIVO_DB):

        with open(ARCHIVO_DB, "r", encoding="utf-8") as archivo:

            datos = json.load(archivo)

            inventario = {
                int(k): v for k, v in datos.get("inventario", {}).items()
            }

            contador_id = datos.get("contador_id", 1)

            # Compatibilidad con bases antiguas: si no existe cantidad_original, se usa el stock actual.
            for item in inventario.values():
                if "cantidad_original" not in item:
                    item["cantidad_original"] = item.get("cantidad", 0)

        actualizar_tabla()

# ---------------- FUNCIONES ---------------- #

def agregar_material():

    serie = entry_serie.get().strip()
    sap = entry_sap.get().strip()
    solot = entry_solot.get().strip()
    documento = entry_documento.get().strip()
    usuario = entry_usuario.get().strip()
    almacen = entry_almacen.get().strip()
    sociedad = entry_sociedad.get().strip()
    centro = entry_centro.get().strip()
    nombre = entry_nombre.get().strip()
    orden = entry_orden.get().strip()
    cantidad = entry_cantidad.get().strip()

    if not all([
        serie, sap, solot, documento, usuario,
        almacen, sociedad, centro,
        nombre, orden, cantidad
    ]):
        messagebox.showwarning("Error", "Complete todos los campos")
        return


    try:
        cantidad = int(cantidad)
    except:
        messagebox.showerror("Error", "La cantidad debe ser numérica")
        return

    global contador_id

    inventario[contador_id] = {
        "serie": serie,
        "sap": sap,
        "solot": solot,
        "documento": documento,
        "usuario": usuario,
        "almacen": almacen,
        "sociedad": sociedad,
        "centro": centro,
        "nombre": nombre,
        "orden": orden,
        "cantidad": cantidad,
        "cantidad_original": cantidad
    }

    contador_id += 1

    actualizar_tabla()
    limpiar_campos()

    guardar_datos()

    messagebox.showinfo("Éxito", "Material agregado correctamente")


def cargar_material_para_modificar():

    global serie_original_modificar

    seleccionado = tabla.selection()

    if not seleccionado:
        messagebox.showwarning("Atención", "Seleccione un material de la tabla para modificar")
        return

    valores = tabla.item(seleccionado[0], "values")

    serie_original_modificar = int(tabla.item(seleccionado[0], "text"))

    limpiar_campos()

    entry_serie.insert(0, valores[0])
    entry_sap.insert(0, valores[1])
    entry_solot.insert(0, valores[2])
    entry_documento.insert(0, valores[3])
    entry_usuario.insert(0, valores[4])
    entry_almacen.insert(0, valores[5])
    entry_sociedad.insert(0, valores[6])
    entry_centro.insert(0, valores[7])
    entry_nombre.insert(0, valores[8])
    entry_orden.insert(0, valores[9])
    entry_cantidad.insert(0, valores[10])

    messagebox.showinfo("Editar", "Datos cargados. Modifique los campos y presione 'Guardar Modificación'.")


def guardar_modificacion():

    global serie_original_modificar

    if serie_original_modificar is None:
        messagebox.showwarning("Atención", "Primero seleccione un material y presione 'Modificar Material'")
        return

    nueva_serie = entry_serie.get().strip()
    sap = entry_sap.get().strip()
    solot = entry_solot.get().strip()
    documento = entry_documento.get().strip()
    usuario = entry_usuario.get().strip()
    almacen = entry_almacen.get().strip()
    sociedad = entry_sociedad.get().strip()
    centro = entry_centro.get().strip()
    nombre = entry_nombre.get().strip()
    orden = entry_orden.get().strip()
    cantidad = entry_cantidad.get().strip()

    if not all([
        nueva_serie, sap, solot, documento, usuario,
        almacen, sociedad, centro,
        nombre, orden, cantidad
    ]):
        messagebox.showwarning("Error", "Complete todos los campos")
        return

    try:
        cantidad = int(cantidad)
    except:
        messagebox.showerror("Error", "La cantidad debe ser numérica")
        return


    if serie_original_modificar in inventario:
        del inventario[serie_original_modificar]

    inventario[serie_original_modificar] = {
        "serie": nueva_serie,
        "sap": sap,
        "solot": solot,
        "documento": documento,
        "usuario": usuario,
        "almacen": almacen,
        "sociedad": sociedad,
        "centro": centro,
        "nombre": nombre,
        "orden": orden,
        "cantidad": cantidad,
        "cantidad_original": max(cantidad, inventario.get(serie_original_modificar, {}).get("cantidad_original", cantidad))
    }

    serie_original_modificar = None

    actualizar_tabla()
    limpiar_campos()

    guardar_datos()

    messagebox.showinfo("Éxito", "Material modificado correctamente")


def eliminar_material():

    seleccionado = tabla.selection()

    if not seleccionado:
        messagebox.showwarning(
            "Atención",
            "Seleccione un material para eliminar"
        )
        return

    respuesta = messagebox.askyesno(
        "Confirmar eliminación",
        "¿Desea eliminar el material seleccionado?"
    )

    if not respuesta:
        return

    item_id = int(tabla.item(seleccionado[0], "text"))

    if item_id in inventario:
        del inventario[item_id]

    actualizar_tabla()
    guardar_datos()

    messagebox.showinfo(
        "Éxito",
        "Material eliminado correctamente"
    )



def rebajar_stock():

    serie = entry_serie_rebaja.get().strip()
    cantidad_rebaja = entry_cantidad_rebaja.get().strip()

    material_encontrado = None

    for key, datos in inventario.items():
        if datos["serie"] == serie:
            material_encontrado = key
            break

    if material_encontrado is None:
        messagebox.showerror("Error", "Material no encontrado")
        return

    try:
        cantidad_rebaja = int(cantidad_rebaja)
    except:
        messagebox.showerror("Error", "Ingrese un número válido")
        return

    stock_actual = inventario[material_encontrado]["cantidad"]

    if cantidad_rebaja > stock_actual:
        messagebox.showwarning("Error", "No hay suficiente stock")
        return

    inventario[material_encontrado]["cantidad"] -= cantidad_rebaja
    stock_disponible = inventario[material_encontrado]["cantidad"]

    lbl_cantidad_rebajada_resultado.config(text=f"Cantidad rebajada: {cantidad_rebaja}")
    lbl_cantidad_disponible_resultado.config(text=f"Cantidad disponible: {stock_disponible}")

    actualizar_tabla()

    guardar_datos()

    messagebox.showinfo(
        "Éxito",
        f"Cantidad rebajada: {cantidad_rebaja}\nCantidad disponible: {stock_disponible}"
    )


def rebajar_stock_por_sap():

    sap = entry_sap_rebaja.get().strip().lower()
    cantidad_rebaja = entry_cantidad_rebaja_sap.get().strip()

    if not sap:
        messagebox.showwarning("Error", "Ingrese el SAP que desea rebajar")
        return

    try:
        cantidad_rebaja = int(cantidad_rebaja)
    except:
        messagebox.showerror("Error", "Ingrese una cantidad válida para rebajar por SAP")
        return

    if cantidad_rebaja <= 0:
        messagebox.showwarning("Error", "La cantidad debe ser mayor a 0")
        return

    materiales_sap = []
    stock_total_disponible = 0

    for key, datos in inventario.items():
        if datos.get("sap", "").strip().lower() == sap:
            stock_actual = int(datos.get("cantidad", 0))
            if stock_actual > 0:
                materiales_sap.append(key)
                stock_total_disponible += stock_actual

    if not materiales_sap:
        messagebox.showerror("Error", "No se encontró stock disponible para ese SAP")
        return

    if cantidad_rebaja > stock_total_disponible:
        messagebox.showwarning(
            "Error",
            f"No hay suficiente stock para ese SAP.\nDisponible actual: {stock_total_disponible}"
        )
        return

    cantidad_pendiente = cantidad_rebaja

    # Rebaja el stock de los materiales que tengan el mismo SAP, en orden de ingreso.
    for key in materiales_sap:
        if cantidad_pendiente == 0:
            break

        stock_actual = int(inventario[key].get("cantidad", 0))
        rebaja_en_item = min(stock_actual, cantidad_pendiente)

        inventario[key]["cantidad"] = stock_actual - rebaja_en_item
        cantidad_pendiente -= rebaja_en_item

    stock_disponible_final = sum(
        int(datos.get("cantidad", 0))
        for datos in inventario.values()
        if datos.get("sap", "").strip().lower() == sap
    )

    cantidad_original_total = sum(
        int(datos.get("cantidad_original", datos.get("cantidad", 0)))
        for datos in inventario.values()
        if datos.get("sap", "").strip().lower() == sap
    )

    cantidad_rebajada_total = cantidad_original_total - stock_disponible_final

    lbl_cantidad_rebajada_resultado.config(
        text=f"Cantidad rebajada por SAP: {cantidad_rebaja}"
    )
    lbl_cantidad_disponible_resultado.config(
        text=f"Disponible SAP {sap.upper()}: {stock_disponible_final}"
    )

    actualizar_tabla()
    guardar_datos()

    messagebox.showinfo(
        "Éxito",
        f"SAP: {sap.upper()}\n"
        f"Rebaja realizada: {cantidad_rebaja}\n"
        f"Total rebajado/consumido: {cantidad_rebajada_total}\n"
        f"Disponible actual: {stock_disponible_final}"
    )



def buscar_por_sap():

    sap_busqueda = entry_buscar_sap.get().strip().lower()

    if not sap_busqueda:
        messagebox.showwarning("Atención", "Ingrese un número SAP para buscar")
        return

    materiales = []
    total_original = 0
    total_disponible = 0

    for key, datos in inventario.items():
        if datos.get("sap", "").strip().lower() == sap_busqueda:
            cantidad_original = int(datos.get("cantidad_original", datos.get("cantidad", 0)))
            cantidad_disponible = int(datos.get("cantidad", 0))
            cantidad_rebajada = cantidad_original - cantidad_disponible

            total_original += cantidad_original
            total_disponible += cantidad_disponible

            materiales.append(
                f"ID: {key} | Serie: {datos.get('serie', '')} | Material: {datos.get('nombre', '')} | "
                f"Total: {cantidad_original} | Rebajado: {cantidad_rebajada} | Disponible: {cantidad_disponible}"
            )

    if not materiales:
        lbl_resultado_busqueda_sap.config(
            text="No se encontraron materiales con ese SAP",
            fg="red"
        )
        return

    total_rebajado = total_original - total_disponible

    resultado = (
        f"SAP: {sap_busqueda.upper()}\n"
        f"Cantidad total: {total_original}\n"
        f"Cantidad rebajada / consumida: {total_rebajado}\n"
        f"Cantidad disponible: {total_disponible}\n\n"
        + "\n".join(materiales)
    )

    lbl_resultado_busqueda_sap.config(text=resultado, fg="black")

def actualizar_tabla():

    for fila in tabla.get_children():
        tabla.delete(fila)

    for key, datos in inventario.items():

        tabla.insert(
            "",
            "end",
            text=str(key),
            values=(
                datos["serie"],
                datos["sap"],
                datos["solot"],
                datos["documento"],
                datos["usuario"],
                datos["almacen"],
                datos["sociedad"],
                datos["centro"],
                datos["nombre"],
                datos["orden"],
                datos["cantidad"]
            )
        )


def limpiar_campos():

    entry_serie.delete(0, tk.END)
    entry_sap.delete(0, tk.END)
    entry_solot.delete(0, tk.END)
    entry_documento.delete(0, tk.END)
    entry_usuario.delete(0, tk.END)
    entry_almacen.delete(0, tk.END)
    entry_sociedad.delete(0, tk.END)
    entry_centro.delete(0, tk.END)
    entry_nombre.delete(0, tk.END)
    entry_orden.delete(0, tk.END)
    entry_cantidad.delete(0, tk.END)


def obtener_filas_inventario():

    encabezados = [
        "ID",
        "Número Serie",
        "SAP",
        "SOLOT",
        "Documento Material",
        "Nombre Usuario",
        "Almacén",
        "Sociedad",
        "Centro",
        "Material",
        "Orden Compra",
        "Stock"
    ]

    filas = []

    for key, datos in inventario.items():
        filas.append([
            key,
            datos.get("serie", ""),
            datos.get("sap", ""),
            datos.get("solot", ""),
            datos.get("documento", ""),
            datos.get("usuario", ""),
            datos.get("almacen", ""),
            datos.get("sociedad", ""),
            datos.get("centro", ""),
            datos.get("nombre", ""),
            datos.get("orden", ""),
            datos.get("cantidad", 0)
        ])

    return encabezados, filas


def exportar_excel():

    if not inventario:
        messagebox.showwarning("Error", "No hay datos para exportar")
        return

    if Workbook is None:
        messagebox.showerror(
            "Falta instalar openpyxl",
            "Para exportar a Excel debes instalar openpyxl.\n\n"
            "Abre CMD y escribe:\n"
            "pip install openpyxl\n\n"
            "También puedes usar el botón 'Exportar CSV', que Excel igual puede abrir."
        )
        return

    ruta = filedialog.asksaveasfilename(
        title="Guardar base de datos en Excel",
        defaultextension=".xlsx",
        initialfile="base_datos_inventario.xlsx",
        filetypes=[("Archivo Excel", "*.xlsx")]
    )

    if not ruta:
        return

    try:
        encabezados, filas = obtener_filas_inventario()

        wb = Workbook()
        ws = wb.active
        ws.title = "Inventario"

        ws.append(encabezados)

        color = PatternFill(
            start_color="1F4E78",
            end_color="1F4E78",
            fill_type="solid"
        )

        for celda in ws[1]:
            celda.font = Font(color="FFFFFF", bold=True)
            celda.fill = color
            celda.alignment = Alignment(horizontal="center")

        for fila in filas:
            ws.append(fila)

        for columna in ws.columns:
            largo_maximo = 0
            letra = columna[0].column_letter
            for celda in columna:
                valor = str(celda.value) if celda.value is not None else ""
                largo_maximo = max(largo_maximo, len(valor))
            ws.column_dimensions[letra].width = largo_maximo + 3

        wb.save(ruta)

        messagebox.showinfo("Éxito", f"Base de datos exportada correctamente:\n{ruta}")

    except PermissionError:
        messagebox.showerror(
            "Error",
            "No se pudo guardar el Excel. Cierra el archivo si está abierto e intenta nuevamente."
        )
    except Exception as error:
        messagebox.showerror("Error", f"No se pudo exportar el Excel:\n{error}")


def exportar_csv():

    if not inventario:
        messagebox.showwarning("Error", "No hay datos para exportar")
        return

    ruta = filedialog.asksaveasfilename(
        title="Guardar base de datos en CSV",
        defaultextension=".csv",
        initialfile="base_datos_inventario.csv",
        filetypes=[("Archivo CSV", "*.csv")]
    )

    if not ruta:
        return

    try:
        encabezados, filas = obtener_filas_inventario()

        with open(ruta, "w", newline="", encoding="utf-8-sig") as archivo:
            escritor = csv.writer(archivo, delimiter=";")
            escritor.writerow(encabezados)
            escritor.writerows(filas)

        messagebox.showinfo("Éxito", f"CSV exportado correctamente:\n{ruta}")

    except PermissionError:
        messagebox.showerror(
            "Error",
            "No se pudo guardar el CSV. Cierra el archivo si está abierto e intenta nuevamente."
        )
    except Exception as error:
        messagebox.showerror("Error", f"No se pudo exportar el CSV:\n{error}")



def importar_csv():

    global contador_id

    ruta = filedialog.askopenfilename(
        title="Seleccionar archivo CSV",
        filetypes=[("Archivo CSV", "*.csv")]
    )

    if not ruta:
        return

    try:

        with open(ruta, "r", encoding="utf-8-sig") as archivo:

            lector = csv.DictReader(archivo, delimiter=";")

            for fila in lector:

                inventario[contador_id] = {
                    "serie": fila.get("Número Serie", ""),
                    "sap": fila.get("SAP", ""),
                    "solot": fila.get("SOLOT", ""),
                    "documento": fila.get("Documento Material", ""),
                    "usuario": fila.get("Nombre Usuario", ""),
                    "almacen": fila.get("Almacén", ""),
                    "sociedad": fila.get("Sociedad", ""),
                    "centro": fila.get("Centro", ""),
                    "nombre": fila.get("Material", ""),
                    "orden": fila.get("Orden Compra", ""),
                    "cantidad": int(fila.get("Stock", 0)),
                    "cantidad_original": int(fila.get("Stock", 0))
                }

                contador_id += 1

        actualizar_tabla()
        guardar_datos()

        messagebox.showinfo(
            "Éxito",
            "Base de datos importada correctamente"
        )

    except Exception as error:
        messagebox.showerror(
            "Error",
            f"No se pudo importar el CSV:\n{error}"
        )

# ---------------- VENTANA ---------------- #

ventana = tk.Tk()
ventana.title("Sistema de Inventario")
ventana.geometry("1500x760")
ventana.config(bg="#f2f2f2")

titulo = tk.Label(
    ventana,
    text="Sistema de Inventario de Materiales",
    font=("Arial", 18, "bold"),
    bg="#f2f2f2"
)

titulo.pack(pady=10)

# ---------------- FRAME AGREGAR ---------------- #

frame_agregar = tk.LabelFrame(
    ventana,
    text="Agregar / Modificar Material",
    padx=10,
    pady=10,
    bg="#f2f2f2"
)

frame_agregar.pack(fill="x", padx=10, pady=5)

# FILA 1
tk.Label(frame_agregar, text="Número Serie", bg="#f2f2f2").grid(row=0, column=0)
entry_serie = tk.Entry(frame_agregar, width=25)
entry_serie.grid(row=0, column=1)

tk.Label(frame_agregar, text="SAP", bg="#f2f2f2").grid(row=0, column=2)
entry_sap = tk.Entry(frame_agregar, width=25)
entry_sap.grid(row=0, column=3)

# FILA 2
tk.Label(frame_agregar, text="SOLOT", bg="#f2f2f2").grid(row=1, column=0)
entry_solot = tk.Entry(frame_agregar, width=25)
entry_solot.grid(row=1, column=1)

tk.Label(frame_agregar, text="Documento Material", bg="#f2f2f2").grid(row=1, column=2)
entry_documento = tk.Entry(frame_agregar, width=25)
entry_documento.grid(row=1, column=3)

# FILA 3
tk.Label(frame_agregar, text="Nombre Usuario", bg="#f2f2f2").grid(row=2, column=0)
entry_usuario = tk.Entry(frame_agregar, width=25)
entry_usuario.grid(row=2, column=1)

tk.Label(frame_agregar, text="Almacén", bg="#f2f2f2").grid(row=2, column=2)
entry_almacen = tk.Entry(frame_agregar, width=25)
entry_almacen.grid(row=2, column=3)

# FILA 4
tk.Label(frame_agregar, text="Sociedad", bg="#f2f2f2").grid(row=3, column=0)
entry_sociedad = tk.Entry(frame_agregar, width=25)
entry_sociedad.grid(row=3, column=1)

tk.Label(frame_agregar, text="Centro", bg="#f2f2f2").grid(row=3, column=2)
entry_centro = tk.Entry(frame_agregar, width=25)
entry_centro.grid(row=3, column=3)

# FILA 5
tk.Label(frame_agregar, text="Nombre Material", bg="#f2f2f2").grid(row=4, column=0)
entry_nombre = tk.Entry(frame_agregar, width=25)
entry_nombre.grid(row=4, column=1)

tk.Label(frame_agregar, text="Orden Compra", bg="#f2f2f2").grid(row=4, column=2)
entry_orden = tk.Entry(frame_agregar, width=25)
entry_orden.grid(row=4, column=3)

# FILA 6
tk.Label(frame_agregar, text="Cantidad", bg="#f2f2f2").grid(row=5, column=0)
entry_cantidad = tk.Entry(frame_agregar, width=25)
entry_cantidad.grid(row=5, column=1)

btn_agregar = tk.Button(
    frame_agregar,
    text="Agregar Material",
    bg="green",
    fg="white",
    width=22,
    command=agregar_material
)

btn_agregar.grid(row=6, column=0, pady=10)

btn_modificar = tk.Button(
    frame_agregar,
    text="Modificar Material",
    bg="#F4B400",
    fg="black",
    width=22,
    command=cargar_material_para_modificar
)

btn_modificar.grid(row=6, column=1, pady=10)

btn_guardar_modificacion = tk.Button(
    frame_agregar,
    text="Guardar Modificación",
    bg="#0F9D58",
    fg="white",
    width=22,
    command=guardar_modificacion
)

btn_guardar_modificacion.grid(row=6, column=2, pady=10)

btn_eliminar = tk.Button(
    frame_agregar,
    text="Eliminar Material",
    bg="#8B0000",
    fg="white",
    width=22,
    command=eliminar_material
)

btn_eliminar.grid(row=6, column=3, pady=10)


# ---------------- FRAME REBAJA ---------------- #

frame_rebaja = tk.LabelFrame(
    ventana,
    text="Rebajar Stock",
    padx=10,
    pady=10,
    bg="#f2f2f2"
)

frame_rebaja.pack(fill="x", padx=10, pady=5)

tk.Label(frame_rebaja, text="Número Serie", bg="#f2f2f2").grid(row=0, column=0)
entry_serie_rebaja = tk.Entry(frame_rebaja, width=30)
entry_serie_rebaja.grid(row=0, column=1)

tk.Label(frame_rebaja, text="Cantidad Rebaja", bg="#f2f2f2").grid(row=1, column=0)
entry_cantidad_rebaja = tk.Entry(frame_rebaja, width=30)
entry_cantidad_rebaja.grid(row=1, column=1)

btn_rebajar = tk.Button(
    frame_rebaja,
    text="Rebajar por Serie",
    bg="red",
    fg="white",
    width=20,
    command=rebajar_stock
)

btn_rebajar.grid(row=2, column=0, columnspan=2, pady=5)

# -------- REBAJA DIRECTA POR SAP -------- #

tk.Label(frame_rebaja, text="SAP", bg="#f2f2f2").grid(row=3, column=0)
entry_sap_rebaja = tk.Entry(frame_rebaja, width=30)
entry_sap_rebaja.grid(row=3, column=1)

tk.Label(frame_rebaja, text="Cantidad Rebaja SAP", bg="#f2f2f2").grid(row=4, column=0)
entry_cantidad_rebaja_sap = tk.Entry(frame_rebaja, width=30)
entry_cantidad_rebaja_sap.grid(row=4, column=1)

btn_rebajar_sap = tk.Button(
    frame_rebaja,
    text="Rebajar por SAP",
    bg="#B00020",
    fg="white",
    width=20,
    command=rebajar_stock_por_sap
)

btn_rebajar_sap.grid(row=5, column=0, columnspan=2, pady=5)

lbl_cantidad_rebajada_resultado = tk.Label(
    frame_rebaja,
    text="Cantidad rebajada: 0",
    bg="#f2f2f2",
    font=("Arial", 10, "bold")
)
lbl_cantidad_rebajada_resultado.grid(row=6, column=0, columnspan=2, pady=3)

lbl_cantidad_disponible_resultado = tk.Label(
    frame_rebaja,
    text="Cantidad disponible: 0",
    bg="#f2f2f2",
    font=("Arial", 10, "bold")
)
lbl_cantidad_disponible_resultado.grid(row=7, column=0, columnspan=2, pady=3)


# -------- BUSQUEDA POR SAP EN REBAJAR STOCK -------- #

tk.Label(frame_rebaja, text="Buscar por SAP", bg="#f2f2f2").grid(row=0, column=3, padx=10)
entry_buscar_sap = tk.Entry(frame_rebaja, width=30)
entry_buscar_sap.grid(row=0, column=4)

btn_buscar_sap = tk.Button(
    frame_rebaja,
    text="Buscar SAP",
    bg="#1F4E78",
    fg="white",
    width=20,
    command=buscar_por_sap
)
btn_buscar_sap.grid(row=1, column=3, columnspan=2, pady=5)

lbl_resultado_busqueda_sap = tk.Label(
    frame_rebaja,
    text="Ingrese un SAP para ver total, rebajado y disponible",
    bg="#f2f2f2",
    font=("Arial", 10, "bold"),
    justify="left",
    anchor="w"
)
lbl_resultado_busqueda_sap.grid(row=2, column=3, rowspan=6, columnspan=3, sticky="w", padx=10)

# ---------------- GUARDAR / EXPORTAR ---------------- #

frame_botones = tk.Frame(ventana, bg="#f2f2f2")
frame_botones.pack(pady=10)

btn_guardar_info = tk.Button(
    frame_botones,
    text="Guardar Información",
    bg="#0F9D58",
    fg="white",
    font=("Arial", 11, "bold"),
    width=25,
    command=guardar_datos_manual
)

btn_guardar_info.grid(row=0, column=0, padx=10)

btn_exportar = tk.Button(
    frame_botones,
    text="Exportar Excel",
    bg="#1F4E78",
    fg="white",
    font=("Arial", 11, "bold"),
    width=25,
    command=exportar_excel
)

btn_exportar.grid(row=0, column=1, padx=10)

btn_exportar_csv = tk.Button(
    frame_botones,
    text="Exportar CSV",
    bg="#6C757D",
    fg="white",
    font=("Arial", 11, "bold"),
    width=25,
    command=exportar_csv
)

btn_exportar_csv.grid(row=0, column=2, padx=10)

btn_importar_csv = tk.Button(
    frame_botones,
    text="Importar CSV",
    bg="#198754",
    fg="white",
    font=("Arial", 11, "bold"),
    width=25,
    command=importar_csv
)

btn_importar_csv.grid(row=0, column=3, padx=10)


# ---------------- TABLA ---------------- #

tabla = ttk.Treeview(
    ventana,
    columns=(
        "Serie",
        "SAP",
        "SOLOT",
        "Documento",
        "Usuario",
        "Almacen",
        "Sociedad",
        "Centro",
        "Nombre",
        "Orden",
        "Stock"
    ),
    show="headings"
)

tabla.heading("Serie", text="Número Serie")
tabla.heading("SAP", text="SAP")
tabla.heading("SOLOT", text="SOLOT")
tabla.heading("Documento", text="Documento Material")
tabla.heading("Usuario", text="Nombre Usuario")
tabla.heading("Almacen", text="Almacén")
tabla.heading("Sociedad", text="Sociedad")
tabla.heading("Centro", text="Centro")
tabla.heading("Nombre", text="Material")
tabla.heading("Orden", text="Orden Compra")
tabla.heading("Stock", text="Stock")

tabla.pack(fill="both", expand=True, padx=10, pady=10)

ventana.protocol("WM_DELETE_WINDOW", cerrar_programa)

cargar_datos()

ventana.mainloop()
