import os
import sys
import json
import urllib.parse
import urllib.request
from datetime import datetime
import pyodbc
from PIL import Image
import win32print
import win32api
import tkinter as tk
from tkinter import ttk, messagebox, Listbox, SINGLE
import customtkinter as ctk
import http.client
import ssl

# Desactivar el rastreo/logging de ODBC en Windows para evitar el error de permisos
pyodbc.pooling = False

# Configuración visual
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

# --------------------------------
# CONFIGURACIÓN TELEGRAM
# --------------------------------
TOKEN_TELEGRAM = "8996375667:AAF5mHj6yqKaPUDITT9Bqr8uGoyI2w11fXw"
CHAT_ID_TELEGRAM = "1975627881"

# --------------------------------
# BASE DE DATOS Y RUTA
# --------------------------------

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

BD = os.path.join(BASE_DIR, "pesa.accdb")
CONFIG_FILE = os.path.join(BASE_DIR, "config.json")

# Diccionarios globales para mapear Nombre -> ID
mapa_clientes = {}
mapa_articulos = {}
mapa_transportistas = {}
mapa_conductores = {}

def obtener_conexion():
    drivers_a_probar = [
        r"Microsoft Access Driver (*.mdb, *.accdb)",
        r"Microsoft Access Driver (*.mdb)",
        r"Microsoft ACE OLEDB.12.0",
        r"Microsoft ACE OLEDB.16.0"
    ]
    
    ultimo_error = None
    for driver in drivers_a_probar:
        try:
            cadena = rf"DRIVER={driver};DBQ={BD};"
            conexion = pyodbc.connect(cadena)
            return conexion
        except Exception as e:
            ultimo_error = e
            continue
            
    raise Exception(f"No se pudo conectar a la base de datos con ningún controlador disponible. Error: {ultimo_error}")

def siguiente_albaran(tipo):
    try:
        conexion = obtener_conexion()
        cursor = conexion.cursor()
        columna = "AlbaranEntrada" if tipo == "Entrada" else "AlbaranSalida"
        cursor.execute(f"SELECT MAX({columna}) FROM Pesos")
        ultimo = cursor.fetchone()[0]
        conexion.close()
        return (ultimo + 1) if ultimo is not None else 1
    except Exception:
        return 1

# --------------------------------
# FUNCIONALIDAD TELEGRAM
# --------------------------------

def enviar_mensaje_telegram(mensaje):
    try:
        payload = json.dumps(
            {
                "chat_id": CHAT_ID_TELEGRAM,
                "text": mensaje,
                "parse_mode": "HTML",
            }
        )

        headers = {
            "Content-Type": "application/json",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
        }

        contexto_ssl = ssl.create_default_context()

        conn = http.client.HTTPSConnection(
            "api.telegram.org", port=443, context=contexto_ssl, timeout=10
        )

        conn.request(
            "POST", f"/bot{TOKEN_TELEGRAM}/sendMessage", payload, headers
        )
        response = conn.getresponse()

        exito = response.status == 200
        conn.close()

        return exito

    except Exception as e:
        print(f"Error al enviar a Telegram: {e}")
        return False

def abrir_ventana_sugerencias(parent_app):
    top = ctk.CTkToplevel(parent_app)
    top.title("Proponer Modificación o Atención")
    top.geometry("500x380")
    top.grab_set()
    top.attributes("-topmost", True)

    ctk.CTkLabel(
        top, 
        text="Proponer Modificación / Reportar Incidencia", 
        font=ctk.CTkFont(size=16, weight="bold")
    ).pack(pady=(15, 5))

    ctk.CTkLabel(
        top, 
        text="Escribe aquí tus sugerencias o los problemas detectados:", 
        font=ctk.CTkFont(size=14)
    ).pack(pady=2)

    txt_mensaje = ctk.CTkTextbox(top, width=420, height=160, corner_radius=8, font=ctk.CTkFont(size=14))
    txt_mensaje.pack(pady=10)

    def enviar():
        texto = txt_mensaje.get("1.0", "end").strip()
        if not texto:
            messagebox.showwarning("Atención", "Escribe un mensaje antes de enviar.", parent=top)
            return

        fecha_hora = datetime.now().strftime("%d/%m/%Y %H:%M")
        mensaje_formateado = (
            f"<b>💡 NUEVA SUGERENCIA / ATENCIÓN</b>\n"
            f"<b>Fecha:</b> {fecha_hora}\n\n"
            f"<b>Mensaje:</b>\n{texto}"
        )

        exito = enviar_mensaje_telegram(mensaje_formateado)

        if exito:
            messagebox.showinfo("Enviado", "¡Gracias! Tu propuesta ha sido enviada con éxito.", parent=top)
            top.destroy()
        else:
            messagebox.showerror("Error", "No se pudo enviar el mensaje. Revisa tu conexión a internet.", parent=top)

    ctk.CTkButton(
        top, 
        text="Enviar a Telegram", 
        fg_color="#0088cc", 
        hover_color="#006699",
        font=ctk.CTkFont(size=14, weight="bold"),
        command=enviar,
        corner_radius=8
    ).pack(pady=10)

# --------------------------------
# BUSCADOR DINÁMICO AUTOCOMPLETABLE
# --------------------------------

class AutocompleteEntry(ctk.CTkEntry):
    def __init__(self, master, lista_opciones=None, **kwargs):
        if "font" not in kwargs:
            kwargs["font"] = ctk.CTkFont(size=14)
        super().__init__(master, **kwargs)
        self.lista_opciones = lista_opciones or []
        self.popup = None
        self.listbox = None
        
        self.bind("<KeyRelease>", self.al_escribir)
        self.bind("<FocusOut>", self.al_perder_foco)

    def set_opciones(self, opciones):
        self.lista_opciones = opciones

    def al_escribir(self, event):
        if event.keysym in ["Up", "Down", "Return", "Escape", "Tab", "Right", "Left"]:
            if event.keysym == "Down" and self.listbox:
                self.listbox.focus_set()
                self.listbox.selection_set(0)
            elif event.keysym == "Escape":
                self.cerrar_popup()
            return

        texto = self.get().strip().lower()

        if not texto:
            self.cerrar_popup()
            return

        coincidencias = [item for item in self.lista_opciones if texto in item.lower()]

        if coincidencias:
            self.mostrar_popup(coincidencias)
        else:
            self.cerrar_popup()

    def mostrar_popup(self, coincidencias):
        if not self.popup:
            self.popup = ctk.CTkToplevel(self)
            self.popup.wm_overrideredirect(True)
            self.popup.attributes("-topmost", True)

            self.listbox = Listbox(
                self.popup, 
                selectmode=SINGLE, 
                font=("Segoe UI", 13),
                bg="#2b2b2b" if ctk.get_appearance_mode() == "Dark" else "#ffffff",
                fg="#ffffff" if ctk.get_appearance_mode() == "Dark" else "#000000",
                selectbackground="#1f538d",
                selectforeground="white",
                bd=1,
                relief="solid"
            )
            self.listbox.pack(fill="both", expand=True)
            self.listbox.bind("<ButtonRelease-1>", self.seleccionar_item)
            self.listbox.bind("<Return>", self.seleccionar_item)

        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        ancho = self.winfo_width()
        alto = min(len(coincidencias) * 26 + 5, 160)

        self.popup.geometry(f"{ancho}x{alto}+{x}+{y}")

        self.listbox.delete(0, 'end')
        for item in coincidencias:
            self.listbox.insert('end', item)

    def seleccionar_item(self, event=None):
        if self.listbox and self.listbox.curselection():
            index = self.listbox.curselection()[0]
            val = self.listbox.get(index)
            self.delete(0, 'end')
            self.insert(0, val)
        self.cerrar_popup()

    def al_perder_foco(self, event):
        self.after(200, self.cerrar_popup)

    def cerrar_popup(self):
        if self.popup:
            self.popup.destroy()
            self.popup = None
            self.listbox = None

def cargar_datos_busqueda(query, entry_widget=None):
    try:
        conexion = obtener_conexion()
        cursor = conexion.cursor()
        cursor.execute(query)
        filas = cursor.fetchall()
        conexion.close()
        
        dicc = {str(f[1]): f[0] for f in filas if f[1]}
        opciones = list(dicc.keys())
        if entry_widget:
            entry_widget.set_opciones(opciones)
            entry_widget.delete(0, 'end')
        return dicc
    except Exception:
        if entry_widget:
            entry_widget.set_opciones([])
            entry_widget.delete(0, 'end')
        return {}

def actualizar_todos_los_combos():
    global mapa_clientes, mapa_articulos, mapa_transportistas, mapa_conductores
    mapa_clientes = cargar_datos_busqueda("SELECT Id, Nombre FROM Clientes ORDER BY Nombre", combo_cliente)
    mapa_articulos = cargar_datos_busqueda("SELECT Id, Articulo FROM Articulos ORDER BY Articulo", combo_articulo)
    mapa_transportistas = cargar_datos_busqueda("SELECT Id, NombreTrans FROM Transportista ORDER BY NombreTrans", combo_trans)
    mapa_conductores = cargar_datos_busqueda("SELECT Id, Nombre FROM Conductor ORDER BY Nombre", combo_cond)

# --------------------------------
# IMPRESIÓN
# --------------------------------

def obtener_bytes_logo_escpos(ruta_imagen, ancho_max=384):
    try:
        if not os.path.exists(ruta_imagen):
            return b""
        img = Image.open(ruta_imagen).convert('L')
        aspecto = img.height / img.width
        nuevo_alto = int(ancho_max * aspecto)
        img = img.resize((ancho_max, nuevo_alto))
        img = img.point(lambda x: 0 if x < 128 else 255, '1')

        ancho_bytes = (img.width + 7) // 8
        header = bytes([0x1D, 0x76, 0x30, 0x00, ancho_bytes % 256, ancho_bytes // 256, img.height % 256, img.height // 256])

        bits = []
        for y in range(img.height):
            for x_byte in range(ancho_bytes):
                byte = 0
                for bit in range(8):
                    x = x_byte * 8 + bit
                    if x < img.width:
                        pixel = img.getpixel((x, y))
                        if pixel == 0:
                            byte |= (1 << (7 - bit))
                bits.append(byte)

        return header + bytes(bits)
    except Exception:
        return b""

def imprimir_ticket_datos(datos):
    try:
        # Obtener la lista de impresoras instaladas en Windows
        impresoras = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
        impresora_predeterminada = win32print.GetDefaultPrinter()

        if not impresoras:
            messagebox.showerror("Error", "No se encontraron impresoras instaladas.")
            return

        # Ventana emergente para seleccionar impresora y número de copias
        top_imp = ctk.CTkToplevel(app)
        top_imp.title("Seleccionar Impresora")
        top_imp.geometry("400x250")
        top_imp.grab_set()
        top_imp.attributes("-topmost", True)

        ctk.CTkLabel(top_imp, text="Impresora:", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(15, 5))
        
        combo_impresoras = ctk.CTkComboBox(top_imp, values=impresoras, width=300)
        combo_impresoras.set(impresora_predeterminada)
        combo_impresoras.pack(pady=5)

        ctk.CTkLabel(top_imp, text="Número de copias:", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(10, 5))
        entry_copias = ctk.CTkEntry(top_imp, width=100)
        entry_copias.insert(0, "1")
        entry_copias.pack(pady=5)

        def confirmar_impresion():
            impresora_nom = combo_impresoras.get()
            try:
                num_copias = int(entry_copias.get())
                if num_copias <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Atención", "Introduce un número entero válido de copias.", parent=top_imp)
                return

            top_imp.destroy()

            # Lógica de impresión
            COMANDO_CENTRAR = b"\x1b\x61\x01"
            COMANDO_IZQUIERDA = b"\x1b\x61\x00"
            COMANDO_CORTE = b"\x1d\x56\x01"

            ruta_logo = os.path.join(BASE_DIR, "logo.JPG")
            bytes_logo = obtener_bytes_logo_escpos(ruta_logo, ancho_max=384)

            lineas = [
                "=============================================",
                " JUAN JOSE GARCIA LLORENS",
                " CAMINO PIEDRA SANTA MARIA",
                " FUENTE DEL MAESTRE",
                " NIF 08879278J",
                "=============================================",
                f"Albaran Nro: {datos['albaran']}",
                f"Fecha      : {datos['fecha']}",
                "----------------------------------------",
                "DATOS DEL CLIENTE:",
                f" Nombre    : {datos.get('cli_nombre', datos.get('cliente', ''))}",
                f" CIF       : {datos.get('cli_cif', '')}",
                f" Dirección : {datos.get('cli_dir', '')}",
                f" Población : {datos.get('cli_pob', '')}",
                "----------------------------------------",
                f"Matricula  : {datos['matricula']}  Remolque: {datos['remolque']}",
                f"Articulo   : {datos['articulo']}",
                "----------------------------------------",
                "TRANSPORTISTA:",
                f" Nombre    : {datos.get('trans_nombre', datos.get('transportista', ''))}",
                f" CIF       : {datos.get('trans_cif', '')}",
                f" Dirección : {datos.get('trans_dir', '')}",
                f" Población : {datos.get('trans_pob', '')}",
                "----------------------------------------",
                "CONDUCTOR:",
                f" Nombre    : {datos.get('cond_nombre', datos.get('conductor', ''))}",
                f" DNI       : {datos.get('cond_dni', '')}",
                "----------------------------------------",
                f"PESO BRUTO : {datos['bruto']:>10.2f} kg",
                f"PESO TARA  : {datos['tara']:>10.2f} kg",
                "----------------------------------------",
                f"PESO NETO  : {datos['neto']:>10.2f} kg",
                "========================================",
                f"Observ.: {datos['observaciones']}\n",
                "Firma:\n\n\n\n\n\n\n\n\n\n\n\n\n\n"
            ]
            
            texto_ticket = "\n".join(lineas).encode("latin1", errors="replace")
            ticket_unico = COMANDO_CENTRAR + bytes_logo + COMANDO_IZQUIERDA + texto_ticket + COMANDO_CORTE
            contenido_impresion = ticket_unico * num_copias

            h_printer = win32print.OpenPrinter(impresora_nom)
            try:
                h_job = win32print.StartDocPrinter(h_printer, 1, ("TicketPesaje", None, "RAW"))
                win32print.StartPagePrinter(h_printer)
                win32print.WritePrinter(h_printer, contenido_impresion)
                win32print.EndPagePrinter(h_printer)
                win32print.EndDocPrinter(h_printer)
            finally:
                win32print.ClosePrinter(h_printer)

            messagebox.showinfo("Impresión", f"Se han enviado {num_copias} copia(s) a:\n{impresora_nom}")

        ctk.CTkButton(top_imp, text="Imprimir", fg_color="#27ae60", hover_color="#1e8449", command=confirmar_impresion).pack(pady=15)

    except Exception as e:
        messagebox.showerror("Error de Impresión", f"No se pudo imprimir:\n{str(e)}")

# --------------------------------
# LÓGICA Y FUNCIONES
# --------------------------------

def cambiar_tipo_pesada(tipo):
    lbl_albaran.configure(text=f"Albarán {tipo}")
    txt_albaran.configure(state="normal")
    txt_albaran.delete(0, 'end')
    txt_albaran.insert(0, str(siguiente_albaran(tipo)))

def obtener_datos_completos_ticket(id_cliente, id_trans, id_cond):
    detalles = {
        "cli_nombre": "", "cli_cif": "", "cli_dir": "", "cli_pob": "",
        "trans_nombre": "", "trans_cif": "", "trans_dir": "", "trans_pob": "",
        "cond_nombre": "", "cond_dni": ""
    }
    try:
        conexion = obtener_conexion()
        cursor = conexion.cursor()

        if id_cliente:
            cursor.execute("SELECT Nombre, CIF, Dirección, Población FROM Clientes WHERE Id = ?", (id_cliente,))
            r = cursor.fetchone()
            if r:
                detalles["cli_nombre"], detalles["cli_cif"], detalles["cli_dir"], detalles["cli_pob"] = [str(x or '') for x in r]

        if id_trans:
            cursor.execute("SELECT NombreTrans, CIFTrans, DirecciónTrans, PoblaciónTrans FROM Transportista WHERE Id = ?", (id_trans,))
            r = cursor.fetchone()
            if r:
                detalles["trans_nombre"], detalles["trans_cif"], detalles["trans_dir"], detalles["trans_pob"] = [str(x or '') for x in r]

        if id_cond:
            cursor.execute("SELECT Nombre, DNI FROM Conductor WHERE Id = ?", (id_cond,))
            r = cursor.fetchone()
            if r:
                detalles["cond_nombre"], detalles["cond_dni"] = [str(x or '') for x in r]

        conexion.close()
    except Exception as e:
        print(f"Error al recuperar datos extendidos: {e}")
    
    return detalles

def limpiar_pesada():
    tipo = seg_tipo_pesada.get()
    txt_albaran.configure(state="normal")
    txt_albaran.delete(0, 'end')
    txt_albaran.insert(0, str(siguiente_albaran(tipo)))

    txt_fecha.delete(0, 'end')
    txt_fecha.insert(0, datetime.now().strftime("%d/%m/%Y %H:%M"))

    combo_cliente.delete(0, 'end')
    combo_articulo.delete(0, 'end')
    combo_trans.delete(0, 'end')
    combo_cond.delete(0, 'end')

    txt_matricula.delete(0, 'end')
    txt_remolque.delete(0, 'end')
    txt_bruto.delete(0, 'end')
    txt_tara.delete(0, 'end')
    txt_obs.delete("1.0", 'end')
    
    txt_neto.configure(state="normal")
    txt_neto.delete(0, 'end')
    txt_neto.configure(state="disabled")

def calcular_neto_en_tiempo_real(event=None):
    try:
        val_bruto = txt_bruto.get().strip()
        val_tara = txt_tara.get().strip()
        
        bruto = float(val_bruto) if val_bruto else 0.0
        tara = float(val_tara) if val_tara else 0.0
        neto = bruto - tara
        
        txt_neto.configure(state="normal")
        txt_neto.delete(0, 'end')
        txt_neto.insert(0, f"{neto:.2f}")
        txt_neto.configure(state="disabled")
    except ValueError:
        # Si el usuario introduce letras o un carácter no numérico, limpia el neto
        txt_neto.configure(state="normal")
        txt_neto.delete(0, 'end')
        txt_neto.configure(state="disabled")    

def guardar_pesada():
    try:
        val_cli = combo_cliente.get().strip()
        val_art = combo_articulo.get().strip()
        val_trans = combo_trans.get().strip()
        val_cond = combo_cond.get().strip()

        if not val_cli:
            messagebox.showwarning("Campo obligatorio", "Debes seleccionar un Cliente para poder guardar la pesada.")
            return

        if val_cli not in mapa_clientes:
            messagebox.showwarning("Atención", f"El cliente '{val_cli}' no existe en la base de datos. Seleccione uno de la lista.")
            return

        if not val_art:
            messagebox.showwarning("Campo obligatorio", "Debes seleccionar un Artículo para poder guardar la pesada.")
            return

        if val_art not in mapa_articulos:
            messagebox.showwarning("Atención", f"El artículo '{val_art}' no existe en la base de datos. Seleccione uno de la lista.")
            return

        if val_trans and val_trans not in mapa_transportistas:
            messagebox.showwarning("Atención", f"El transportista '{val_trans}' no existe en la base de datos. Seleccione uno válido o déjelo vacío.")
            return

        if val_cond and val_cond not in mapa_conductores:
            messagebox.showwarning("Atención", f"El conductor '{val_cond}' no existe en la base de datos. Seleccione uno válido o déjelo vacío.")
            return

        tipo = seg_tipo_pesada.get()
        bruto = float(txt_bruto.get()) if txt_bruto.get() else 0.0
        tara = float(txt_tara.get()) if txt_tara.get() else 0.0
        neto = bruto - tara

        txt_neto.configure(state="normal")
        txt_neto.delete(0, 'end')
        txt_neto.insert(0, str(neto))
        txt_neto.configure(state="disabled")

        num_albaran = int(txt_albaran.get())
        
        fecha_str = txt_fecha.get().strip()
        try:
            fecha_dt = datetime.strptime(fecha_str, "%d/%m/%Y %H:%M")
        except ValueError:
            messagebox.showerror("Error de Fecha", "Por favor introduce la fecha en formato DD/MM/AAAA HH:MM")
            return

        alb_entrada = num_albaran if tipo == "Entrada" else None
        alb_salida = num_albaran if tipo == "Salida" else None

        id_cliente = mapa_clientes.get(val_cli)
        id_articulo = mapa_articulos.get(val_art)
        id_trans = mapa_transportistas.get(val_trans) if val_trans else None
        id_cond = mapa_conductores.get(val_cond) if val_cond else None

        conexion = obtener_conexion()
        cursor = conexion.cursor()

        cursor.execute(
            """
            INSERT INTO Pesos
            (
                AlbaranEntrada, AlbaranSalida, Fecha, Cliente, Matricula,
                Remolque, Articulo, PesoBruto, PesoTara,
                PesoNeto, Observaciones, Transportista, Conductor
            )
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            alb_entrada,
            alb_salida,
            fecha_dt,
            id_cliente,
            txt_matricula.get(),
            txt_remolque.get(),
            id_articulo,
            bruto,
            tara,
            neto,
            txt_obs.get("1.0", 'end').strip(),
            id_trans,
            id_cond
        )

        conexion.commit()
        conexion.close()

        messagebox.showinfo("Éxito", f"Pesada de {tipo} guardada correctamente")

        if messagebox.askyesno("Imprimir", "¿Desea imprimir el ticket de esta pesada?"):
            detalles = obtener_datos_completos_ticket(id_cliente, id_trans, id_cond)
            datos_ticket = {
                "tipo": tipo,
                "albaran": num_albaran,
                "fecha": fecha_str,
                "matricula": txt_matricula.get(),
                "remolque": txt_remolque.get(),
                "articulo": val_art,
                "bruto": bruto,
                "tara": tara,
                "neto": neto,
                "observaciones": txt_obs.get("1.0", 'end').strip(),
                **detalles
            }
            imprimir_ticket_datos(datos_ticket)

        limpiar_pesada()
        cargar_historial_pesos()

    except Exception as e:
        messagebox.showerror("Error", str(e))

def cargar_historial_pesos(filtro=None):
    for fila in tabla_pesos.get_children():
        tabla_pesos.delete(fila)
    
    if filtro is None:
        filtro = seg_filtro_historial.get()

    try:
        conexion = obtener_conexion()
        cursor = conexion.cursor()
        
        query_base = """
            SELECT 
                p.Id, p.AlbaranEntrada, p.AlbaranSalida, p.Fecha, 
                c.Nombre AS NomCliente, p.Matricula, p.Remolque, 
                a.Articulo AS NomArticulo, t.NombreTrans, cond.Nombre AS NomConductor, 
                p.PesoBruto, p.PesoTara, p.PesoNeto, p.Observaciones,
                p.Cliente, p.Transportista, p.Conductor
            FROM (((Pesos p
            LEFT JOIN Clientes c ON p.Cliente = c.Id)
            LEFT JOIN Articulos a ON p.Articulo = a.Id)
            LEFT JOIN Transportista t ON p.Transportista = t.Id)
            LEFT JOIN Conductor cond ON p.Conductor = cond.Id
        """

        if filtro == "Entradas":
            query = query_base + " WHERE p.AlbaranEntrada IS NOT NULL ORDER BY p.Fecha DESC"
        elif filtro == "Salidas":
            query = query_base + " WHERE p.AlbaranSalida IS NOT NULL ORDER BY p.Fecha DESC"
        else:
            query = query_base + " ORDER BY p.Fecha DESC"

        cursor.execute(query)
        for reg in cursor.fetchall():
            id_db = reg[0]
            fecha_fmt = reg[3].strftime("%d/%m/%Y %H:%M") if isinstance(reg[3], datetime) else str(reg[3])
            tipo_reg = "Entrada" if reg[1] is not None else "Salida"
            num_alb = reg[1] if reg[1] is not None else reg[2]
            obs = reg[13] if reg[13] else ""
            
            tabla_pesos.insert("", "end", values=(
                id_db, tipo_reg, num_alb, fecha_fmt, 
                reg[4] or "", reg[5] or "", reg[6] or "", reg[7] or "", 
                reg[8] or "", reg[9] or "", reg[10], reg[11], reg[12], obs,
                reg[14], reg[15], reg[16]
            ))
        
        conexion.close()
    except Exception as e:
        messagebox.showerror("Error al cargar historial", str(e))

def eliminar_pesada_historial():
    item = tabla_pesos.selection()
    if not item:
        messagebox.showwarning("Atención", "Seleccione un registro del historial para eliminar")
        return
    
    vals = tabla_pesos.item(item[0], "values")
    id_db = vals[0]

    if messagebox.askyesno("Confirmar", "¿Desea eliminar la pesada seleccionada?"):
        try:
            conexion = obtener_conexion()
            cursor = conexion.cursor()
            cursor.execute("DELETE FROM Pesos WHERE Id = ?", (id_db,))
            conexion.commit()
            conexion.close()

            messagebox.showinfo("Éxito", "Pesada eliminada correctamente")
            cargar_historial_pesos()
        except Exception as e:
            messagebox.showerror("Error", str(e))

def abrir_ventana_editar_pesada():
    item = tabla_pesos.selection()
    if not item:
        messagebox.showwarning("Atención", "Seleccione una pesada del historial para modificar")
        return

    vals = tabla_pesos.item(item[0], "values")
    id_db, tipo, num_alb, fecha, cliente, mat, rem, art, trans, cond, bruto, tara, neto, obs = vals[:14]

    top = ctk.CTkToplevel(app)
    top.title(f"Modificar Pesada ID: {id_db}")
    top.geometry("560x740")
    top.grab_set()

    frame_edit = ctk.CTkFrame(top, corner_radius=12)
    frame_edit.pack(padx=15, pady=15, fill="both", expand=True)

    ctk.CTkLabel(frame_edit, text=f"Editando Pesada #{num_alb} ({tipo})", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

    f_grid = ctk.CTkFrame(frame_edit, fg_color="transparent")
    f_grid.pack(padx=10, pady=5, fill="both")

    def make_combo(lbl, values, default_val, row):
        ctk.CTkLabel(f_grid, text=lbl, font=ctk.CTkFont(size=14, weight="bold")).grid(row=row, column=0, sticky="e", padx=10, pady=6)
        c = AutocompleteEntry(f_grid, width=300, lista_opciones=values, corner_radius=8, font=ctk.CTkFont(size=14))
        if default_val:
            c.insert(0, str(default_val))
        c.grid(row=row, column=1, sticky="w", padx=10, pady=6)
        return c

    def make_entry(lbl, default_val, row):
        ctk.CTkLabel(f_grid, text=lbl, font=ctk.CTkFont(size=14, weight="bold")).grid(row=row, column=0, sticky="e", padx=10, pady=6)
        e = ctk.CTkEntry(f_grid, width=300, corner_radius=8, font=ctk.CTkFont(size=14))
        e.insert(0, str(default_val) if default_val else "")
        e.grid(row=row, column=1, sticky="w", padx=10, pady=6)
        return e

    e_fecha = make_entry("Fecha/Hora (DD/MM/AAAA HH:MM):", fecha, 0)
    cb_cli = make_combo("Cliente:", list(mapa_clientes.keys()), cliente, 1)
    e_mat = make_entry("Matrícula:", mat, 2)
    e_rem = make_entry("Remolque:", rem, 3)
    cb_art = make_combo("Artículo:", list(mapa_articulos.keys()), art, 4)
    cb_trans = make_combo("Transportista:", list(mapa_transportistas.keys()), trans, 5)
    cb_cond = make_combo("Conductor:", list(mapa_conductores.keys()), cond, 6)
    e_bruto = make_entry("Peso Bruto (kg):", bruto, 7)
    e_tara = make_entry("Peso Tara (kg):", tara, 8)

    ctk.CTkLabel(f_grid, text="Observaciones:", font=ctk.CTkFont(size=14, weight="bold")).grid(row=9, column=0, sticky="ne", padx=10, pady=6)
    txt_e_obs = ctk.CTkTextbox(f_grid, width=300, height=60, corner_radius=8, font=ctk.CTkFont(size=14))
    txt_e_obs.insert("1.0", obs)
    txt_e_obs.grid(row=9, column=1, sticky="w", padx=10, pady=6)

    def guardar_edicion():
        try:
            val_c = cb_cli.get().strip()
            val_a = cb_art.get().strip()
            val_t = cb_trans.get().strip()
            val_cd = cb_cond.get().strip()

            if not val_c or val_c not in mapa_clientes:
                messagebox.showwarning("Atención", "Debe seleccionar un Cliente válido.", parent=top)
                return
            if not val_a or val_a not in mapa_articulos:
                messagebox.showwarning("Atención", "Debe seleccionar un Artículo válido.", parent=top)
                return
            if val_t and val_t not in mapa_transportistas:
                messagebox.showwarning("Atención", f"El transportista '{val_t}' no existe.", parent=top)
                return
            if val_cd and val_cd not in mapa_conductores:
                messagebox.showwarning("Atención", f"El conductor '{val_cd}' no existe.", parent=top)
                return

            nueva_fecha_dt = datetime.strptime(e_fecha.get().strip(), "%d/%m/%Y %H:%M")
            b_val = float(e_bruto.get()) if e_bruto.get() else 0.0
            t_val = float(e_tara.get()) if e_tara.get() else 0.0
            n_val = b_val - t_val

            conexion = obtener_conexion()
            cursor = conexion.cursor()

            cursor.execute(
                """
                UPDATE Pesos SET 
                    Fecha = ?, Cliente = ?, Matricula = ?, Remolque = ?,
                    Articulo = ?, Transportista = ?, Conductor = ?,
                    PesoBruto = ?, PesoTara = ?, PesoNeto = ?, Observaciones = ?
                WHERE Id = ?
                """,
                nueva_fecha_dt, 
                mapa_clientes.get(val_c), 
                e_mat.get(), 
                e_rem.get(),
                mapa_articulos.get(val_a), 
                mapa_transportistas.get(val_t) if val_t else None, 
                mapa_conductores.get(val_cd) if val_cd else None,
                b_val, t_val, n_val, txt_e_obs.get("1.0", "end").strip(),
                id_db
            )

            conexion.commit()
            conexion.close()

            messagebox.showinfo("Éxito", "Pesada actualizada correctamente")
            top.destroy()
            cargar_historial_pesos()

        except ValueError:
            messagebox.showerror("Error de Formato", "Formato de fecha inválido. Utilice el formato: DD/MM/AAAA HH:MM", parent=top)
        except Exception as ex:
            messagebox.showerror("Error", str(ex), parent=top)

    ctk.CTkButton(frame_edit, text="Guardar Cambios", fg_color="#27ae60", hover_color="#1e8449", font=ctk.CTkFont(size=14, weight="bold"), command=guardar_edicion, corner_radius=8).pack(pady=15)

def imprimir_ticket_historial():
    item = tabla_pesos.selection()
    if not item:
        messagebox.showwarning("Atención", "Seleccione una pesada del historial para imprimir")
        return

    vals = tabla_pesos.item(item[0], "values")
    id_db, tipo, num_alb, fecha, cliente, mat, rem, art, trans, cond, bruto, tara, neto, obs = vals[:14]
    id_cliente, id_trans, id_cond = vals[14], vals[15], vals[16]

    detalles = obtener_datos_completos_ticket(id_cliente, id_trans, id_cond)

    datos_ticket = {
        "tipo": tipo,
        "albaran": num_alb,
        "fecha": fecha,
        "matricula": mat,
        "remolque": rem,
        "articulo": art,
        "bruto": float(bruto) if bruto else 0.0,
        "tara": float(tara) if tara else 0.0,
        "neto": float(neto) if neto else 0.0,
        "observaciones": obs,
        **detalles
    }
    imprimir_ticket_datos(datos_ticket)

# --------------------------------
# MANTENIMIENTO CRUD
# --------------------------------

class AbmTab(ctk.CTkFrame):
    def __init__(self, parent, tabla_db, id_col, campos):
        super().__init__(parent, fg_color="transparent")
        self.tabla_db = tabla_db
        self.id_col = id_col
        self.campos = campos
        self.entries = {}
        self.id_seleccionado = None

        self.crear_interfaz()
        self.cargar_datos()

    def crear_interfaz(self):
        frame_form = ctk.CTkFrame(self, corner_radius=12)
        frame_form.pack(fill="x", padx=15, pady=10)

        for idx, (col, label_text) in enumerate(self.campos.items()):
            ctk.CTkLabel(frame_form, text=label_text, font=ctk.CTkFont(size=14, weight="bold")).grid(row=idx, column=0, sticky="e", padx=15, pady=8)
            ent = ctk.CTkEntry(frame_form, width=350, corner_radius=8, font=ctk.CTkFont(size=14))
            ent.grid(row=idx, column=1, sticky="w", padx=15, pady=8)
            self.entries[col] = ent

        frame_bot = ctk.CTkFrame(self, fg_color="transparent")
        frame_bot.pack(fill="x", padx=15, pady=5)

        ctk.CTkButton(frame_bot, text="Añadir", fg_color="#27ae60", hover_color="#1e8449", command=self.agregar, width=110, height=35, font=ctk.CTkFont(size=14, weight="bold"), corner_radius=8).pack(side="left", padx=5)
        ctk.CTkButton(frame_bot, text="Modificar", fg_color="#e67e22", hover_color="#d35400", command=self.modificar, width=110, height=35, font=ctk.CTkFont(size=14, weight="bold"), corner_radius=8).pack(side="left", padx=5)
        ctk.CTkButton(frame_bot, text="Eliminar", fg_color="#c0392b", hover_color="#962d22", command=self.eliminar, width=110, height=35, font=ctk.CTkFont(size=14, weight="bold"), corner_radius=8).pack(side="left", padx=5)
        ctk.CTkButton(frame_bot, text="Limpiar", fg_color="#7f8c8d", hover_color="#636e72", command=self.limpiar_form, width=110, height=35, font=ctk.CTkFont(size=14, weight="bold"), corner_radius=8).pack(side="left", padx=5)

        frame_tabla = ctk.CTkFrame(self, corner_radius=12)
        frame_tabla.pack(fill="both", expand=True, padx=15, pady=10)

        cols = ["ID"] + list(self.campos.keys())
        self.tree = ttk.Treeview(frame_tabla, columns=cols, show="headings")
        self.tree.heading("ID", text="ID")
        self.tree.column("ID", width=60, anchor="center")

        for col, label_text in self.campos.items():
            self.tree.heading(col, text=label_text)
            self.tree.column(col, width=200)

        vsb = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        
        self.tree.pack(side="left", fill="both", expand=True, padx=(10,0), pady=10)
        vsb.pack(side="right", fill="y", padx=5, pady=10)

        self.tree.bind("<<TreeviewSelect>>", self.seleccionar_registro)

    def cargar_datos(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        try:
            conexion = obtener_conexion()
            cursor = conexion.cursor()
            cols_str = ", ".join([self.id_col] + list(self.campos.keys()))
            cursor.execute(f"SELECT {cols_str} FROM {self.tabla_db}")
            for reg in cursor.fetchall():
                self.tree.insert("", "end", values=tuple(reg))
            conexion.close()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def seleccionar_registro(self, event):
        item = self.tree.selection()
        if item:
            valores = self.tree.item(item[0], "values")
            self.id_seleccionado = valores[0]
            for idx, col in enumerate(self.campos.keys()):
                self.entries[col].delete(0, 'end')
                self.entries[col].insert(0, valores[idx + 1])

    def limpiar_form(self):
        self.id_seleccionado = None
        for ent in self.entries.values():
            ent.delete(0, 'end')

    def agregar(self):
        try:
            conexion = obtener_conexion()
            cursor = conexion.cursor()
            cols = list(self.campos.keys())
            cols_str = ", ".join(cols)
            placeholders = ", ".join(["?"] * len(cols))
            vals = [self.entries[c].get() for c in cols]

            cursor.execute(f"INSERT INTO {self.tabla_db} ({cols_str}) VALUES ({placeholders})", vals)
            conexion.commit()
            conexion.close()

            messagebox.showinfo("Éxito", "Registro añadido correctamente")
            self.limpiar_form()
            self.cargar_datos()
            actualizar_todos_los_combos()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def modificar(self):
        if not self.id_seleccionado:
            messagebox.showwarning("Atención", "Seleccione un registro")
            return
        try:
            conexion = obtener_conexion()
            cursor = conexion.cursor()
            cols = list(self.campos.keys())
            set_str = ", ".join([f"{c} = ?" for c in cols])
            vals = [self.entries[c].get() for c in cols] + [self.id_seleccionado]

            cursor.execute(f"UPDATE {self.tabla_db} SET {set_str} WHERE {self.id_col} = ?", vals)
            conexion.commit()
            conexion.close()

            messagebox.showinfo("Éxito", "Registro modificado correctamente")
            self.limpiar_form()
            self.cargar_datos()
            actualizar_todos_los_combos()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def eliminar(self):
        if not self.id_seleccionado:
            messagebox.showwarning("Atención", "Seleccione un registro")
            return
        if messagebox.askyesno("Confirmar", "¿Desea eliminar el registro?"):
            try:
                conexion = obtener_conexion()
                cursor = conexion.cursor()
                cursor.execute(f"DELETE FROM {self.tabla_db} WHERE {self.id_col} = ?", (self.id_seleccionado,))
                conexion.commit()
                conexion.close()

                messagebox.showinfo("Éxito", "Registro eliminado correctamente")
                self.limpiar_form()
                self.cargar_datos()
                actualizar_todos_los_combos()
            except Exception as e:
                messagebox.showerror("Error", str(e))

# --------------------------------
# PESTAÑAS Y NAVEGACIÓN
# --------------------------------

class ChromeTabsApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("CONTROL DE PESADAS - SOFTWARE DE GESTIÓN")
        self.geometry("1200x780")

        self.tab_buttons = {}
        self.tab_frames = {}
        self.current_tab = None

        self.tab_bar = ctk.CTkFrame(self, height=48, fg_color="#1e272c", corner_radius=0)
        self.tab_bar.pack(fill="x", side="top")

        self.btn_sugerencia = ctk.CTkButton(
            self.tab_bar,
            text="💬 Sugerencias",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#0088cc",
            hover_color="#006699",
            corner_radius=8,
            width=130,
            height=34,
            command=lambda: abrir_ventana_sugerencias(self)
        )
        self.btn_sugerencia.pack(side="right", padx=10, pady=5)

        self.content_area = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.content_area.pack(fill="both", expand=True)

    def add_tab(self, name, frame_class_or_instance):
        btn = ctk.CTkButton(
            self.tab_bar,
            text=name,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#2c3e50",
            text_color="#a0aab2",
            hover_color="#34495e",
            corner_radius=12,
            height=38,
            width=150,
            command=lambda n=name: self.select_tab(n)
        )
        btn.pack(side="left", padx=(6, 2), pady=5)

        frame = frame_class_or_instance
        frame.pack_forget()

        self.tab_buttons[name] = btn
        self.tab_frames[name] = frame

        if self.current_tab is None:
            self.select_tab(name)

    def select_tab(self, name):
        if self.current_tab in self.tab_frames:
            self.tab_frames[self.current_tab].pack_forget()
            self.tab_buttons[self.current_tab].configure(fg_color="#2c3e50", text_color="#a0aab2")

        self.tab_frames[name].pack(fill="both", expand=True, in_=self.content_area)
        self.tab_buttons[name].configure(fg_color="#1f538d", text_color="white")
        self.current_tab = name

# --------------------------------
# INICIALIZACIÓN
# --------------------------------

app = ChromeTabsApp()

style = ttk.Style()
style.theme_use("clam")
style.configure("Treeview.Heading", font=("Segoe UI", 12, "bold"), background="#1f538d", foreground="white")
style.configure("Treeview", font=("Segoe UI", 13), rowheight=32)

# --- VISTA: NUEVA PESADA ---
frame_pesada = ctk.CTkFrame(app.content_area, fg_color="transparent")

frame_tipo = ctk.CTkFrame(frame_pesada, corner_radius=12)
frame_tipo.pack(padx=20, pady=(15, 5), fill="x")

ctk.CTkLabel(frame_tipo, text="Tipo de Pesada:", font=ctk.CTkFont(size=14, weight="bold")).pack(side="left", padx=20, pady=10)

seg_tipo_pesada = ctk.CTkSegmentedButton(
    frame_tipo,
    values=["Entrada", "Salida"],
    font=ctk.CTkFont(size=14, weight="bold"),
    selected_color="#1f538d",
    selected_hover_color="#14375e",
    command=cambiar_tipo_pesada,
    corner_radius=8
)
seg_tipo_pesada.set("Entrada")
seg_tipo_pesada.pack(side="left", padx=10, pady=10)

frame_form = ctk.CTkFrame(frame_pesada, corner_radius=12)
frame_form.pack(padx=20, pady=10, fill="both")

frame_form.grid_columnconfigure((1, 3), weight=1)

lbl_albaran = ctk.CTkLabel(frame_form, text="Albarán Entrada", font=ctk.CTkFont(size=14, weight="bold"))
lbl_albaran.grid(row=0, column=0, sticky="e", padx=15, pady=10)

txt_albaran = ctk.CTkEntry(frame_form, width=170, font=ctk.CTkFont(size=14), corner_radius=8)
txt_albaran.grid(row=0, column=1, sticky="w", padx=15, pady=10)
txt_albaran.insert(0, str(siguiente_albaran("Entrada")))

ctk.CTkLabel(frame_form, text="Fecha/Hora", font=ctk.CTkFont(size=14, weight="bold")).grid(row=0, column=2, sticky="e", padx=15, pady=10)
txt_fecha = ctk.CTkEntry(frame_form, width=190, font=ctk.CTkFont(size=14), corner_radius=8)
txt_fecha.grid(row=0, column=3, sticky="w", padx=15, pady=10)
txt_fecha.insert(0, datetime.now().strftime("%d/%m/%Y %H:%M"))

ctk.CTkLabel(frame_form, text="Cliente *", font=ctk.CTkFont(size=14, weight="bold")).grid(row=1, column=0, sticky="e", padx=15, pady=10)
combo_cliente = AutocompleteEntry(frame_form, width=380, corner_radius=8)
combo_cliente.grid(row=1, column=1, columnspan=3, sticky="w", padx=15, pady=10)

ctk.CTkLabel(frame_form, text="Matrícula", font=ctk.CTkFont(size=14, weight="bold")).grid(row=2, column=0, sticky="e", padx=15, pady=10)
txt_matricula = ctk.CTkEntry(frame_form, width=170, font=ctk.CTkFont(size=14), corner_radius=8)
txt_matricula.grid(row=2, column=1, sticky="w", padx=15, pady=10)

ctk.CTkLabel(frame_form, text="Remolque", font=ctk.CTkFont(size=14, weight="bold")).grid(row=2, column=2, sticky="e", padx=15, pady=10)
txt_remolque = ctk.CTkEntry(frame_form, width=190, font=ctk.CTkFont(size=14), corner_radius=8)
txt_remolque.grid(row=2, column=3, sticky="w", padx=15, pady=10)

ctk.CTkLabel(frame_form, text="Artículo *", font=ctk.CTkFont(size=14, weight="bold")).grid(row=3, column=0, sticky="e", padx=15, pady=10)
combo_articulo = AutocompleteEntry(frame_form, width=380, corner_radius=8)
combo_articulo.grid(row=3, column=1, columnspan=3, sticky="w", padx=15, pady=10)

ctk.CTkLabel(frame_form, text="Transportista", font=ctk.CTkFont(size=14, weight="bold")).grid(row=4, column=0, sticky="e", padx=15, pady=10)
combo_trans = AutocompleteEntry(frame_form, width=380, corner_radius=8)
combo_trans.grid(row=4, column=1, columnspan=3, sticky="w", padx=15, pady=10)

ctk.CTkLabel(frame_form, text="Conductor", font=ctk.CTkFont(size=14, weight="bold")).grid(row=5, column=0, sticky="e", padx=15, pady=10)
combo_cond = AutocompleteEntry(frame_form, width=380, corner_radius=8)
combo_cond.grid(row=5, column=1, columnspan=3, sticky="w", padx=15, pady=10)

ctk.CTkLabel(frame_form, text="Peso Bruto (kg)", font=ctk.CTkFont(size=14, weight="bold")).grid(row=6, column=0, sticky="e", padx=15, pady=10)
txt_bruto = ctk.CTkEntry(frame_form, width=170, font=ctk.CTkFont(size=14), corner_radius=8)
txt_bruto.grid(row=6, column=1, sticky="w", padx=15, pady=10)
# --- ENLAZAR EVENTO DE TECLADO ---
txt_bruto.bind("<KeyRelease>", calcular_neto_en_tiempo_real)

ctk.CTkLabel(frame_form, text="Peso Tara (kg)", font=ctk.CTkFont(size=14, weight="bold")).grid(row=6, column=2, sticky="e", padx=15, pady=10)
txt_tara = ctk.CTkEntry(frame_form, width=190, font=ctk.CTkFont(size=14), corner_radius=8)
txt_tara.grid(row=6, column=3, sticky="w", padx=15, pady=10)
# --- ENLAZAR EVENTO DE TECLADO ---
txt_tara.bind("<KeyRelease>", calcular_neto_en_tiempo_real)

ctk.CTkLabel(frame_form, text="Peso Neto (kg)", font=ctk.CTkFont(size=14, weight="bold")).grid(row=7, column=0, sticky="e", padx=15, pady=10)
txt_neto = ctk.CTkEntry(frame_form, width=170, font=ctk.CTkFont(size=14, weight="bold"), state="disabled", corner_radius=8)
txt_neto.grid(row=7, column=1, sticky="w", padx=15, pady=10)

ctk.CTkLabel(frame_form, text="Observaciones", font=ctk.CTkFont(size=14, weight="bold")).grid(row=8, column=0, sticky="ne", padx=15, pady=10)
txt_obs = ctk.CTkTextbox(frame_form, width=380, height=65, font=ctk.CTkFont(size=14), corner_radius=8)
txt_obs.grid(row=8, column=1, columnspan=3, sticky="w", padx=15, pady=10)

frame_bot_pesada = ctk.CTkFrame(frame_pesada, fg_color="transparent")
frame_bot_pesada.pack(pady=10)

ctk.CTkButton(frame_bot_pesada, text="Guardar Pesada", fg_color="#27ae60", hover_color="#1e8449", font=ctk.CTkFont(size=14, weight="bold"), command=guardar_pesada, height=40, corner_radius=8).grid(row=0, column=0, padx=10)
ctk.CTkButton(frame_bot_pesada, text="Limpiar Formulario", fg_color="#f39c12", hover_color="#d68910", font=ctk.CTkFont(size=14, weight="bold"), command=limpiar_pesada, height=40, corner_radius=8).grid(row=0, column=1, padx=10)
ctk.CTkButton(frame_bot_pesada, text="Cerrar", fg_color="#e74c3c", hover_color="#c0392b", font=ctk.CTkFont(size=14, weight="bold"), command=app.destroy, height=40, corner_radius=8).grid(row=0, column=2, padx=10)

# --- VISTA: HISTORIAL ---
frame_historial = ctk.CTkFrame(app.content_area, fg_color="transparent")

frame_top_hist = ctk.CTkFrame(frame_historial, corner_radius=12)
frame_top_hist.pack(padx=15, pady=(15, 5), fill="x")

ctk.CTkLabel(frame_top_hist, text="Mostrar Registros:", font=ctk.CTkFont(size=14, weight="bold")).pack(side="left", padx=15, pady=10)

seg_filtro_historial = ctk.CTkSegmentedButton(
    frame_top_hist,
    values=["Todas", "Entradas", "Salidas"],
    font=ctk.CTkFont(size=14, weight="bold"),
    selected_color="#1f538d",
    selected_hover_color="#14375e",
    command=cargar_historial_pesos,
    corner_radius=8
)
seg_filtro_historial.set("Todas")
seg_filtro_historial.pack(side="left", padx=10, pady=10)

ctk.CTkButton(frame_top_hist, text="Imprimir Ticket", fg_color="#2980b9", hover_color="#1f618d", font=ctk.CTkFont(size=14, weight="bold"), height=35, command=imprimir_ticket_historial, corner_radius=8).pack(side="right", padx=10, pady=10)
ctk.CTkButton(frame_top_hist, text="Eliminar", fg_color="#c0392b", hover_color="#962d22", font=ctk.CTkFont(size=14, weight="bold"), height=35, command=eliminar_pesada_historial, corner_radius=8).pack(side="right", padx=5, pady=10)
ctk.CTkButton(frame_top_hist, text="Modificar", fg_color="#e67e22", hover_color="#d35400", font=ctk.CTkFont(size=14, weight="bold"), height=35, command=abrir_ventana_editar_pesada, corner_radius=8).pack(side="right", padx=5, pady=10)

frame_tabla_pesos = ctk.CTkFrame(frame_historial, corner_radius=12)
frame_tabla_pesos.pack(fill="both", expand=True, padx=15, pady=10)

cols_p = ("id", "tipo", "alb", "fecha", "cli", "mat", "rem", "art", "trans", "cond", "bruto", "tara", "neto", "obs")
tabla_pesos = ttk.Treeview(frame_tabla_pesos, columns=cols_p, show="headings")

headers = [("id", "ID", 50), ("tipo", "Tipo", 75), ("alb", "Albarán", 75), ("fecha", "Fecha/Hora", 130), 
           ("cli", "Cliente", 130), ("mat", "Matrícula", 80), ("rem", "Remolque", 80), 
           ("art", "Artículo", 120), ("trans", "Transportista", 130), ("cond", "Conductor", 120), 
           ("bruto", "Bruto", 70), ("tara", "Tara", 70), ("neto", "Neto", 70), ("obs", "Observaciones", 120)]

for id_c, text, w in headers:
    tabla_pesos.heading(id_c, text=text)
    tabla_pesos.column(id_c, width=w, anchor="center" if "bruto" in id_c or "tara" in id_c or "neto" in id_c or "alb" in id_c or "tipo" in id_c or "id" in id_c else "w")

vsb_p = ttk.Scrollbar(frame_tabla_pesos, orient="vertical", command=tabla_pesos.yview)
hsb_p = ttk.Scrollbar(frame_tabla_pesos, orient="horizontal", command=tabla_pesos.xview)
tabla_pesos.configure(yscrollcommand=vsb_p.set, xscrollcommand=hsb_p.set)

hsb_p.pack(side="bottom", fill="x", padx=10)
vsb_p.pack(side="right", fill="y", padx=5, pady=10)
tabla_pesos.pack(side="left", fill="both", expand=True, padx=(10,0), pady=10)

# --- REGISTRO DE PESTAÑAS ---
app.add_tab("  Nueva Pesada  ", frame_pesada)
app.add_tab("  Historial  ", frame_historial)
app.add_tab("  Artículos  ", AbmTab(app.content_area, "Articulos", "Id", {"Articulo": "Artículo"}))
app.add_tab("  Clientes  ", AbmTab(app.content_area, "Clientes", "Id", {"Nombre": "Nombre", "CIF": "CIF", "Dirección": "Dirección", "Población": "Población"}))
app.add_tab("  Transportistas  ", AbmTab(app.content_area, "Transportista", "Id", {"NombreTrans": "Nombre", "CIFTrans": "CIF", "DirecciónTrans": "Dirección", "PoblaciónTrans": "Población"}))
app.add_tab("  Conductores  ", AbmTab(app.content_area, "Conductor", "Id", {"Nombre": "Nombre", "DNI": "DNI"}))

# Carga inicial de datos y vaciado del formulario
actualizar_todos_los_combos()
limpiar_pesada()
cargar_historial_pesos()

app.mainloop()