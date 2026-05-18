import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import sqlite3
from datetime import datetime, timedelta
from PIL import Image, ImageTk
import io
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
import webbrowser

class SistemaAlfombrasAvanzado:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Gestión de Alfombras - Versión Avanzada")
        self.root.geometry("900x700")
        self.root.configure(bg="#fcfcf9")
        
        # Inicializar base de datos
        self.inicializar_db()
        
        # Variables temporales
        self.imagenes_temp = []  # Lista de imágenes para un registro
        self.imagen_actual_grande = None
        
        # Verificar y hacer backup semanal automático
        self.verificar_backup_semanal()
        
        # Mostrar pantalla principal
        self.pantalla_principal()
    
    def inicializar_db(self):
        """Crear base de datos y tablas si no existen"""
        self.conn = sqlite3.connect('alfombras.db')
        self.cursor = self.conn.cursor()
        
        # Tabla de clientes
        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS clientes (
                id TEXT PRIMARY KEY,
                nombre TEXT NOT NULL,
                direccion TEXT,
                contacto TEXT,
                fecha_registro TEXT
            )
        ''')
        
        # Tabla de registros de alfombras (modificada)
        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS registros (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cliente_id TEXT NOT NULL,
                info_cliente TEXT,
                link_maps TEXT,
                estatus TEXT DEFAULT 'En Proceso',
                fecha TEXT NOT NULL,
                FOREIGN KEY (cliente_id) REFERENCES clientes(id)
            )
        ''')
        
        # Tabla de alfombras (múltiples por registro)
        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS alfombras (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                registro_id INTEGER NOT NULL,
                medida TEXT NOT NULL,
                precio REAL NOT NULL,
                imagen BLOB,
                FOREIGN KEY (registro_id) REFERENCES registros(id)
            )
        ''')
        
        # Tabla de backups semanales
        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS backups_semanales (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                semana TEXT NOT NULL,
                fecha_backup TEXT NOT NULL,
                archivo_excel TEXT
            )
        ''')
        
        self.conn.commit()
    
    def verificar_backup_semanal(self):
        """Verificar si es sábado y hacer backup automático"""
        hoy = datetime.now()
        
        # Si es sábado (weekday 5)
        if hoy.weekday() == 5:
            # Obtener número de semana
            semana_actual = hoy.strftime("%Y-W%U")
            
            # Verificar si ya se hizo backup esta semana
            self.cursor.execute(
                "SELECT * FROM backups_semanales WHERE semana = ?",
                (semana_actual,)
            )
            
            if not self.cursor.fetchone():
                self.hacer_backup_semanal_auto()
    
    def hacer_backup_semanal_auto(self):
        """Hacer backup automático semanal"""
        try:
            hoy = datetime.now()
            semana = hoy.strftime("%Y-W%U")
            archivo = f"backup_semana_{semana}.xlsx"
            
            # Obtener ganancias de la semana
            inicio_semana = hoy - timedelta(days=hoy.weekday())
            
            self.cursor.execute('''
                SELECT r.fecha, c.nombre, c.contacto, 
                       GROUP_CONCAT(a.precio) as precios
                FROM registros r
                JOIN clientes c ON r.cliente_id = c.id
                JOIN alfombras a ON r.id = a.registro_id
                WHERE r.fecha >= ?
                GROUP BY r.id
            ''', (inicio_semana.strftime("%Y-%m-%d"),))
            
            registros = self.cursor.fetchall()
            
            # Crear Excel
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = f"Semana {semana}"
            
            # Encabezados
            headers = ["Fecha", "Cliente", "Contacto", "Total Venta"]
            ws.append(headers)
            
            for cell in ws[1]:
                cell.font = Font(bold=True, size=12)
                cell.fill = PatternFill(start_color="21808d", end_color="21808d", fill_type="solid")
            
            # Datos
            total_semanal = 0
            for registro in registros:
                fecha, nombre, contacto, precios = registro
                precios_list = [float(p) for p in precios.split(',')]
                total = sum(precios_list)
                total_semanal += total
                
                ws.append([fecha, nombre, contacto, f"${total:.2f}"])
            
            # Total
            ws.append([])
            ws.append(["", "", "TOTAL SEMANAL:", f"${total_semanal:.2f}"])
            
            wb.save(archivo)
            
            # Registrar backup
            self.cursor.execute(
                "INSERT INTO backups_semanales (semana, fecha_backup, archivo_excel) VALUES (?, ?, ?)",
                (semana, hoy.strftime("%Y-%m-%d"), archivo)
            )
            self.conn.commit()
            
        except Exception as e:
            print(f"Error en backup automático: {e}")
    
    def limpiar_ventana(self):
        """Limpiar todos los widgets de la ventana"""
        for widget in self.root.winfo_children():
            widget.destroy()
    
    def pantalla_principal(self):
        """Pantalla inicial con opciones principales"""
        self.limpiar_ventana()
        
        # Frame principal
        frame = tk.Frame(self.root, bg="#fcfcf9")
        frame.place(relx=0.5, rely=0.5, anchor="center")
        
        # Título de bienvenida
        titulo = tk.Label(
            frame,
            text="🏠 Sistema de Gestión de Alfombras",
            font=("Arial", 24, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        )
        titulo.pack(pady=20)
        
        subtitulo = tk.Label(
            frame,
            text="Versión Avanzada - Control Total",
            font=("Arial", 12),
            bg="#fcfcf9",
            fg="#626c71"
        )
        subtitulo.pack(pady=(0, 30))
        
        # Contenedor de botones en grid
        btn_frame = tk.Frame(frame, bg="#fcfcf9")
        btn_frame.pack()
        
        # Primera fila de botones
        btn_ingresar = tk.Button(
            btn_frame,
            text="📝 Ingresar Alfombra",
            command=self.ventana_ingresar,
            font=("Arial", 12, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            width=22,
            height=2,
            cursor="hand2",
            relief="flat"
        )
        btn_ingresar.grid(row=0, column=0, padx=10, pady=8)
        
        btn_consultar = tk.Button(
            btn_frame,
            text="🔍 Consultar Alfombra",
            command=self.ventana_consultar,
            font=("Arial", 12, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            width=22,
            height=2,
            cursor="hand2",
            relief="flat"
        )
        btn_consultar.grid(row=0, column=1, padx=10, pady=8)
        
        # Segunda fila
        btn_registros = tk.Button(
            btn_frame,
            text="📋 Ver Registros",
            command=self.ventana_registros,
            font=("Arial", 12, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            width=22,
            height=2,
            cursor="hand2",
            relief="flat"
        )
        btn_registros.grid(row=1, column=0, padx=10, pady=8)
        
        btn_historial = tk.Button(
            btn_frame,
            text="📜 Historial (Entregadas)",
            command=self.ventana_historial,
            font=("Arial", 12, "bold"),
            bg="#626c71",
            fg="#f5f5f5",
            width=22,
            height=2,
            cursor="hand2",
            relief="flat"
        )
        btn_historial.grid(row=1, column=1, padx=10, pady=8)
        
        # Tercera fila
        btn_ganancias = tk.Button(
            btn_frame,
            text="💰 Ganancias",
            command=self.ventana_ganancias,
            font=("Arial", 12, "bold"),
            bg="#a87b40",
            fg="#fcfcf9",
            width=22,
            height=2,
            cursor="hand2",
            relief="flat"
        )
        btn_ganancias.grid(row=2, column=0, padx=10, pady=8)
        
        btn_clientes = tk.Button(
            btn_frame,
            text="👥 Gestión de Clientes",
            command=self.ventana_clientes,
            font=("Arial", 12, "bold"),
            bg="#32b8c6",
            fg="#fcfcf9",
            width=22,
            height=2,
            cursor="hand2",
            relief="flat"
        )
        btn_clientes.grid(row=2, column=1, padx=10, pady=8)
    
    def ventana_ingresar(self):
        """Ventana para ingresar nueva alfombra con múltiples imágenes"""
        self.limpiar_ventana()
        self.imagenes_temp = []
        
        # Frame principal con scroll
        main_frame = tk.Frame(self.root, bg="#fcfcf9")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Título
        titulo = tk.Label(
            main_frame,
            text="📝 Ingresar Nuevo Registro de Alfombras",
            font=("Arial", 20, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        )
        titulo.pack(pady=(0, 20))
        
        # Canvas con scrollbar
        canvas = tk.Canvas(main_frame, bg="#fcfcf9")
        scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#fcfcf9")
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Pack canvas y scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # SECCIÓN 1: ID del Cliente
        frame_cliente = tk.LabelFrame(
            scrollable_frame,
            text="1. Información del Cliente",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            fg="#13343b",
            padx=20,
            pady=15
        )
        frame_cliente.pack(fill=tk.X, padx=10, pady=10)
        
        tk.Label(
            frame_cliente,
            text="ID del Cliente (4 dígitos):",
            font=("Arial", 11, "bold"),
            bg="#fffffe",
            fg="#13343b"
        ).grid(row=0, column=0, sticky="w", pady=5)
        
        self.entry_cliente_id = tk.Entry(
            frame_cliente,
            font=("Arial", 11),
            bg="#fcfcf9",
            width=15
        )
        self.entry_cliente_id.grid(row=0, column=1, sticky="w", padx=10, pady=5)
        
        btn_buscar_cliente = tk.Button(
            frame_cliente,
            text="🔍 Buscar",
            command=self.buscar_cliente_por_id,
            font=("Arial", 10),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_buscar_cliente.grid(row=0, column=2, padx=5, pady=5)
        
        btn_nuevo_cliente = tk.Button(
            frame_cliente,
            text="➕ Nuevo Cliente",
            command=self.crear_cliente_rapido,
            font=("Arial", 10),
            bg="#626c71",
            fg="#f5f5f5",
            cursor="hand2",
            relief="flat"
        )
        btn_nuevo_cliente.grid(row=0, column=3, padx=5, pady=5)
        
        # Campos autocompletables
        tk.Label(
            frame_cliente,
            text="Nombre:",
            font=("Arial", 11, "bold"),
            bg="#fffffe",
            fg="#13343b"
        ).grid(row=1, column=0, sticky="w", pady=5)
        
        self.entry_nombre_cliente = tk.Entry(
            frame_cliente,
            font=("Arial", 11),
            bg="#f5f5f5",
            width=40,
            state="readonly"
        )
        self.entry_nombre_cliente.grid(row=1, column=1, columnspan=3, sticky="ew", padx=10, pady=5)
        
        tk.Label(
            frame_cliente,
            text="Dirección (Modificable):",
            font=("Arial", 11, "bold"),
            bg="#fffffe",
            fg="#13343b"
        ).grid(row=2, column=0, sticky="w", pady=5)
        
        self.entry_direccion = tk.Entry(
            frame_cliente,
            font=("Arial", 11),
            bg="#fcfcf9",
            width=40
        )
        self.entry_direccion.grid(row=2, column=1, columnspan=3, sticky="ew", padx=10, pady=5)
        
        tk.Label(
            frame_cliente,
            text="Contacto (Modificable):",
            font=("Arial", 11, "bold"),
            bg="#fffffe",
            fg="#13343b"
        ).grid(row=3, column=0, sticky="w", pady=5)
        
        self.entry_contacto = tk.Entry(
            frame_cliente,
            font=("Arial", 11),
            bg="#fcfcf9",
            width=40
        )
        self.entry_contacto.grid(row=3, column=1, columnspan=3, sticky="ew", padx=10, pady=5)
        
        # SECCIÓN 2: Información Adicional
        frame_info = tk.LabelFrame(
            scrollable_frame,
            text="2. Información Adicional",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            fg="#13343b",
            padx=20,
            pady=15
        )
        frame_info.pack(fill=tk.X, padx=10, pady=10)
        
        tk.Label(
            frame_info,
            text="Información del Cliente:",
            font=("Arial", 11, "bold"),
            bg="#fffffe",
            fg="#13343b"
        ).grid(row=0, column=0, sticky="nw", pady=5)
        
        self.text_info_cliente = tk.Text(
            frame_info,
            font=("Arial", 10),
            bg="#fcfcf9",
            height=3,
            width=50
        )
        self.text_info_cliente.grid(row=0, column=1, sticky="ew", padx=10, pady=5)
        
        tk.Label(
            frame_info,
            text="Link Google Maps:",
            font=("Arial", 11, "bold"),
            bg="#fffffe",
            fg="#13343b"
        ).grid(row=1, column=0, sticky="w", pady=5)
        
        self.entry_maps = tk.Entry(
            frame_info,
            font=("Arial", 10),
            bg="#fcfcf9",
            width=50
        )
        self.entry_maps.grid(row=1, column=1, sticky="ew", padx=10, pady=5)
        
        # SECCIÓN 3: Alfombras (hasta 20)
        frame_alfombras = tk.LabelFrame(
            scrollable_frame,
            text="3. Alfombras del Registro (Máximo 20)",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            fg="#13343b",
            padx=20,
            pady=15
        )
        frame_alfombras.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Contenedor de alfombras
        self.frame_lista_alfombras = tk.Frame(frame_alfombras, bg="#fffffe")
        self.frame_lista_alfombras.pack(fill=tk.BOTH, expand=True, pady=10)
        
        # Botón agregar alfombra
        btn_agregar_alfombra = tk.Button(
            frame_alfombras,
            text="➕ Agregar Alfombra",
            command=self.agregar_alfombra_campo,
            font=("Arial", 11, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_agregar_alfombra.pack(pady=10)
        
        # Agregar primera alfombra por defecto
        self.agregar_alfombra_campo()
        
        # Botones finales
        frame_botones = tk.Frame(main_frame, bg="#fcfcf9")
        frame_botones.pack(pady=20)
        
        btn_guardar = tk.Button(
            frame_botones,
            text="💾 Guardar Registro Completo",
            command=self.guardar_registro_completo,
            font=("Arial", 12, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            width=25,
            cursor="hand2",
            relief="flat"
        )
        btn_guardar.pack(side=tk.LEFT, padx=5)
        
        btn_menu = tk.Button(
            frame_botones,
            text="🏠 Menú Principal",
            command=self.pantalla_principal,
            font=("Arial", 12),
            bg="#a87b40",
            fg="#fcfcf9",
            width=20,
            cursor="hand2",
            relief="flat"
        )
        btn_menu.pack(side=tk.LEFT, padx=5)
    
    def buscar_cliente_por_id(self):
        """Buscar cliente por ID y autocompletar campos"""
        cliente_id = self.entry_cliente_id.get().strip()
        
        if not cliente_id:
            messagebox.showwarning("ID vacío", "Ingrese un ID de cliente")
            return
        
        self.cursor.execute(
            "SELECT nombre, direccion, contacto FROM clientes WHERE id = ?",
            (cliente_id,)
        )
        
        resultado = self.cursor.fetchone()
        
        if resultado:
            nombre, direccion, contacto = resultado
            
            # Autocompletar campos
            self.entry_nombre_cliente.config(state="normal")
            self.entry_nombre_cliente.delete(0, tk.END)
            self.entry_nombre_cliente.insert(0, nombre)
            self.entry_nombre_cliente.config(state="readonly")
            
            self.entry_direccion.delete(0, tk.END)
            self.entry_direccion.insert(0, direccion or "")
            
            self.entry_contacto.delete(0, tk.END)
            self.entry_contacto.insert(0, contacto or "")
            
            messagebox.showinfo("Cliente encontrado", f"Cliente: {nombre}")
        else:
            messagebox.showwarning(
                "Cliente no encontrado",
                f"No existe cliente con ID: {cliente_id}\nPuede crear uno nuevo."
            )
    
    def crear_cliente_rapido(self):
        """Crear nuevo cliente desde ventana de ingreso"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Crear Nuevo Cliente")
        ventana.geometry("400x300")
        ventana.configure(bg="#fcfcf9")
        ventana.transient(self.root)
        ventana.grab_set()
        
        tk.Label(
            ventana,
            text="Crear Nuevo Cliente",
            font=("Arial", 14, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        ).pack(pady=20)
        
        frame_form = tk.Frame(ventana, bg="#fcfcf9")
        frame_form.pack(padx=30, pady=10, fill=tk.BOTH, expand=True)
        
        # ID
        tk.Label(frame_form, text="ID (4 dígitos):", font=("Arial", 10, "bold"), bg="#fcfcf9").grid(row=0, column=0, sticky="w", pady=5)
        entry_id = tk.Entry(frame_form, font=("Arial", 10), width=25)
        entry_id.grid(row=0, column=1, pady=5, padx=10)
        
        # Nombre
        tk.Label(frame_form, text="Nombre Completo:", font=("Arial", 10, "bold"), bg="#fcfcf9").grid(row=1, column=0, sticky="w", pady=5)
        entry_nombre = tk.Entry(frame_form, font=("Arial", 10), width=25)
        entry_nombre.grid(row=1, column=1, pady=5, padx=10)
        
        # Dirección
        tk.Label(frame_form, text="Dirección:", font=("Arial", 10, "bold"), bg="#fcfcf9").grid(row=2, column=0, sticky="w", pady=5)
        entry_dir = tk.Entry(frame_form, font=("Arial", 10), width=25)
        entry_dir.grid(row=2, column=1, pady=5, padx=10)
        
        # Contacto
        tk.Label(frame_form, text="Contacto:", font=("Arial", 10, "bold"), bg="#fcfcf9").grid(row=3, column=0, sticky="w", pady=5)
        entry_cont = tk.Entry(frame_form, font=("Arial", 10), width=25)
        entry_cont.grid(row=3, column=1, pady=5, padx=10)
        
        def guardar_cliente():
            cliente_id = entry_id.get().strip()
            nombre = entry_nombre.get().strip()
            direccion = entry_dir.get().strip()
            contacto = entry_cont.get().strip()
            
            if not cliente_id or len(cliente_id) != 4 or not cliente_id.isdigit():
                messagebox.showerror("Error", "El ID debe ser de 4 dígitos")
                return
            
            if not nombre:
                messagebox.showerror("Error", "El nombre es obligatorio")
                return
            
            try:
                self.cursor.execute(
                    "INSERT INTO clientes (id, nombre, direccion, contacto, fecha_registro) VALUES (?, ?, ?, ?, ?)",
                    (cliente_id, nombre, direccion, contacto, datetime.now().strftime("%Y-%m-%d"))
                )
                self.conn.commit()
                
                # Autocompletar en ventana principal
                self.entry_cliente_id.delete(0, tk.END)
                self.entry_cliente_id.insert(0, cliente_id)
                self.buscar_cliente_por_id()
                
                messagebox.showinfo("Éxito", "Cliente creado correctamente")
                ventana.destroy()
                
            except sqlite3.IntegrityError:
                messagebox.showerror("Error", f"Ya existe un cliente con el ID: {cliente_id}")
        
        btn_guardar = tk.Button(
            ventana,
            text="💾 Guardar Cliente",
            command=guardar_cliente,
            font=("Arial", 11, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_guardar.pack(pady=20)
    
    def agregar_alfombra_campo(self):
        """Agregar campo para una nueva alfombra"""
        if len(self.imagenes_temp) >= 20:
            messagebox.showwarning("Límite alcanzado", "Máximo 20 alfombras por registro")
            return
        
        numero = len(self.imagenes_temp) + 1
        
        # Frame para una alfombra
        frame_alfombra = tk.Frame(self.frame_lista_alfombras, bg="#f5f5f5", relief="solid", bd=1)
        frame_alfombra.pack(fill=tk.X, pady=5, padx=10)
        
        # Título
        tk.Label(
            frame_alfombra,
            text=f"Alfombra #{numero}",
            font=("Arial", 11, "bold"),
            bg="#f5f5f5",
            fg="#13343b"
        ).grid(row=0, column=0, columnspan=3, pady=5)
        
        # Medida
        tk.Label(
            frame_alfombra,
            text="Medida:",
            font=("Arial", 10),
            bg="#f5f5f5"
        ).grid(row=1, column=0, sticky="w", padx=10, pady=5)
        
        entry_medida = tk.Entry(frame_alfombra, font=("Arial", 10), width=20)
        entry_medida.grid(row=1, column=1, padx=5, pady=5)
        
        # Precio
        tk.Label(
            frame_alfombra,
            text="Precio ($):",
            font=("Arial", 10),
            bg="#f5f5f5"
        ).grid(row=2, column=0, sticky="w", padx=10, pady=5)
        
        entry_precio = tk.Entry(frame_alfombra, font=("Arial", 10), width=20)
        entry_precio.grid(row=2, column=1, padx=5, pady=5)
        
        # Preview imagen
        canvas_img = tk.Canvas(frame_alfombra, width=100, height=100, bg="#e0e0e0")
        canvas_img.grid(row=1, column=2, rowspan=2, padx=10, pady=5)
        
        # Botón cargar imagen
        btn_cargar = tk.Button(
            frame_alfombra,
            text="📷 Cargar Imagen",
            command=lambda: self.cargar_imagen_alfombra(numero-1, canvas_img),
            font=("Arial", 9),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_cargar.grid(row=3, column=2, pady=5)
        
        # Guardar referencia
        self.imagenes_temp.append({
            'frame': frame_alfombra,
            'medida': entry_medida,
            'precio': entry_precio,
            'canvas': canvas_img,
            'imagen_bytes': None,
            'imagen_tk': None
        })
    
    def cargar_imagen_alfombra(self, index, canvas_widget):
        """Cargar imagen para una alfombra específica"""
        ruta = filedialog.askopenfilename(
            title="Seleccionar imagen",
            filetypes=[("Imágenes", "*.png *.jpg *.jpeg *.gif *.bmp")]
        )
        
        if ruta:
            try:
                # Leer imagen
                with open(ruta, 'rb') as file:
                    imagen_bytes = file.read()
                
                # Preview
                imagen = Image.open(io.BytesIO(imagen_bytes))
                imagen.thumbnail((100, 100))
                foto = ImageTk.PhotoImage(imagen)
                
                canvas_widget.delete("all")
                canvas_widget.create_image(50, 50, image=foto, anchor="center")
                
                # Guardar referencia
                self.imagenes_temp[index]['imagen_bytes'] = imagen_bytes
                self.imagenes_temp[index]['imagen_tk'] = foto
                
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo cargar la imagen: {str(e)}")
    
    def guardar_registro_completo(self):
        """Guardar registro completo con múltiples alfombras"""
        # Validar cliente
        cliente_id = self.entry_cliente_id.get().strip()
        if not cliente_id:
            messagebox.showwarning("Cliente requerido", "Debe ingresar un ID de cliente")
            return
        
        # Verificar que existe el cliente
        self.cursor.execute("SELECT id FROM clientes WHERE id = ?", (cliente_id,))
        if not self.cursor.fetchone():
            messagebox.showerror("Error", "El cliente no existe. Créelo primero.")
            return
        
        # Validar que hay al menos una alfombra
        alfombras_validas = []
        for alf in self.imagenes_temp:
            medida = alf['medida'].get().strip()
            precio = alf['precio'].get().strip()
            
            if medida and precio:
                try:
                    precio_float = float(precio)
                    alfombras_validas.append({
                        'medida': medida,
                        'precio': precio_float,
                        'imagen': alf['imagen_bytes']
                    })
                except ValueError:
                    messagebox.showerror("Error", "Precio inválido")
                    return
        
        if not alfombras_validas:
            messagebox.showwarning("Sin alfombras", "Debe agregar al menos una alfombra")
            return
        
        try:
            # Crear registro principal
            info_cliente = self.text_info_cliente.get("1.0", tk.END).strip()
            link_maps = self.entry_maps.get().strip()
            fecha_actual = datetime.now().strftime("%Y-%m-%d")
            
            self.cursor.execute('''
                INSERT INTO registros (cliente_id, info_cliente, link_maps, estatus, fecha)
                VALUES (?, ?, ?, 'En Proceso', ?)
            ''', (cliente_id, info_cliente, link_maps, fecha_actual))
            
            registro_id = self.cursor.lastrowid
            
            # Guardar alfombras
            for alf in alfombras_validas:
                self.cursor.execute('''
                    INSERT INTO alfombras (registro_id, medida, precio, imagen)
                    VALUES (?, ?, ?, ?)
                ''', (registro_id, alf['medida'], alf['precio'], alf['imagen']))
            
            self.conn.commit()
            
            messagebox.showinfo(
                "Éxito",
                f"Registro guardado correctamente\n{len(alfombras_validas)} alfombra(s) registrada(s)"
            )
            
            # Limpiar formulario
            self.ventana_ingresar()
            
        except Exception as e:
            self.conn.rollback()
            messagebox.showerror("Error", f"Error al guardar: {str(e)}")
    
    def ventana_consultar(self):
        """Ventana para consultar alfombras"""
        self.limpiar_ventana()
        
        main_frame = tk.Frame(self.root, bg="#fcfcf9")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        titulo = tk.Label(
            main_frame,
            text="🔍 Consultar Registros",
            font=("Arial", 20, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        )
        titulo.pack(pady=(0, 20))
        
        # Frame de búsqueda
        frame_busqueda = tk.Frame(main_frame, bg="#fffffe", relief="solid", bd=1)
        frame_busqueda.pack(fill=tk.X, pady=(0, 20))
        
        tk.Label(
            frame_busqueda,
            text="Buscar por ID Cliente:",
            font=("Arial", 11, "bold"),
            bg="#fffffe"
        ).pack(side=tk.LEFT, padx=20, pady=15)
        
        self.entry_buscar_consulta = tk.Entry(
            frame_busqueda,
            font=("Arial", 11),
            width=20
        )
        self.entry_buscar_consulta.pack(side=tk.LEFT, padx=10, pady=15)
        
        btn_buscar = tk.Button(
            frame_busqueda,
            text="🔍 Buscar",
            command=self.buscar_registros_consulta,
            font=("Arial", 11, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_buscar.pack(side=tk.LEFT, padx=5, pady=15)
        
        btn_mostrar_todos = tk.Button(
            frame_busqueda,
            text="📋 Mostrar Todos",
            command=lambda: self.mostrar_registros_consulta(),
            font=("Arial", 11),
            bg="#626c71",
            fg="#f5f5f5",
            cursor="hand2",
            relief="flat"
        )
        btn_mostrar_todos.pack(side=tk.LEFT, padx=5, pady=15)
        
        # Frame de resultados
        frame_resultados = tk.Frame(main_frame, bg="#fcfcf9")
        frame_resultados.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = tk.Scrollbar(frame_resultados)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.canvas_consulta = tk.Canvas(
            frame_resultados,
            bg="#fcfcf9",
            yscrollcommand=scrollbar.set
        )
        self.canvas_consulta.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.canvas_consulta.yview)
        
        self.frame_interno_consulta = tk.Frame(self.canvas_consulta, bg="#fcfcf9")
        self.canvas_consulta.create_window((0, 0), window=self.frame_interno_consulta, anchor="nw")
        
        self.frame_interno_consulta.bind(
            "<Configure>",
            lambda e: self.canvas_consulta.configure(scrollregion=self.canvas_consulta.bbox("all"))
        )
        
        # Botones inferiores
        frame_botones = tk.Frame(main_frame, bg="#fcfcf9")
        frame_botones.pack(pady=20)
        
        btn_menu = tk.Button(
            frame_botones,
            text="🏠 Menú Principal",
            command=self.pantalla_principal,
            font=("Arial", 11),
            bg="#a87b40",
            fg="#fcfcf9",
            width=18,
            cursor="hand2",
            relief="flat"
        )
        btn_menu.pack(side=tk.LEFT, padx=5)
    
    def buscar_registros_consulta(self):
        """Buscar registros por ID de cliente"""
        cliente_id = self.entry_buscar_consulta.get().strip()
        
        if not cliente_id:
            messagebox.showwarning("Campo vacío", "Ingrese un ID de cliente")
            return
        
        self.mostrar_registros_consulta(cliente_id)
    
    def mostrar_registros_consulta(self, cliente_id=None):
        """Mostrar registros en consulta"""
        # Limpiar resultados
        for widget in self.frame_interno_consulta.winfo_children():
            widget.destroy()
        
        if cliente_id:
            query = '''
                SELECT r.id, r.cliente_id, c.nombre, r.estatus, r.fecha,
                       COUNT(a.id) as num_alfombras
                FROM registros r
                JOIN clientes c ON r.cliente_id = c.id
                LEFT JOIN alfombras a ON r.id = a.registro_id
                WHERE r.cliente_id = ? AND r.estatus != 'Entregada'
                GROUP BY r.id
                ORDER BY r.fecha DESC
            '''
            self.cursor.execute(query, (cliente_id,))
        else:
            query = '''
                SELECT r.id, r.cliente_id, c.nombre, r.estatus, r.fecha,
                       COUNT(a.id) as num_alfombras
                FROM registros r
                JOIN clientes c ON r.cliente_id = c.id
                LEFT JOIN alfombras a ON r.id = a.registro_id
                WHERE r.estatus != 'Entregada'
                GROUP BY r.id
                ORDER BY r.fecha DESC
            '''
            self.cursor.execute(query)
        
        registros = self.cursor.fetchall()
        
        if not registros:
            tk.Label(
                self.frame_interno_consulta,
                text="No se encontraron registros",
                font=("Arial", 14),
                bg="#fcfcf9",
                fg="#626c71"
            ).pack(pady=50)
            return
        
        for registro in registros:
            self.mostrar_tarjeta_registro(registro)
    
    def mostrar_tarjeta_registro(self, registro):
        """Mostrar tarjeta de registro en consulta"""
        reg_id, cliente_id, nombre, estatus, fecha, num_alfombras = registro
        
        frame = tk.Frame(
            self.frame_interno_consulta,
            bg="#fffffe",
            relief="solid",
            bd=1,
            cursor="hand2"
        )
        frame.pack(fill=tk.X, padx=10, pady=5)
        
        # Hacer clickeable
        frame.bind("<Button-1>", lambda e: self.ver_detalle_registro(reg_id))
        
        # Información
        info_frame = tk.Frame(frame, bg="#fffffe")
        info_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=15, pady=10)
        
        tk.Label(
            info_frame,
            text=f"Cliente: {nombre} (ID: {cliente_id})",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            fg="#13343b",
            anchor="w"
        ).pack(fill=tk.X)
        
        tk.Label(
            info_frame,
            text=f"Fecha: {fecha}",
            font=("Arial", 10),
            bg="#fffffe",
            fg="#626c71",
            anchor="w"
        ).pack(fill=tk.X)
        
        tk.Label(
            info_frame,
            text=f"Alfombras: {num_alfombras}",
            font=("Arial", 10),
            bg="#fffffe",
            fg="#626c71",
            anchor="w"
        ).pack(fill=tk.X)
        
        # Estatus
        color_estatus = {
            'En Proceso': '#ff5459',
            'En Proceso de Entrega': '#a87b40',
            'Entregada': '#21808d'
        }
        
        tk.Label(
            frame,
            text=estatus,
            font=("Arial", 11, "bold"),
            bg=color_estatus.get(estatus, '#626c71'),
            fg="#fcfcf9",
            padx=15,
            pady=5
        ).pack(side=tk.RIGHT, padx=15, pady=10)
        
        # Hacer todos los widgets clickeables
        for widget in frame.winfo_children():
            widget.bind("<Button-1>", lambda e: self.ver_detalle_registro(reg_id))
            for child in widget.winfo_children():
                child.bind("<Button-1>", lambda e: self.ver_detalle_registro(reg_id))
    
    def ver_detalle_registro(self, registro_id):
        """Ver detalle completo de un registro en ventana grande"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Detalle del Registro")
        ventana.geometry("800x600")
        ventana.configure(bg="#fcfcf9")
        
        # Obtener información del registro
        self.cursor.execute('''
            SELECT r.cliente_id, c.nombre, c.direccion, c.contacto,
                   r.info_cliente, r.link_maps, r.estatus, r.fecha
            FROM registros r
            JOIN clientes c ON r.cliente_id = c.id
            WHERE r.id = ?
        ''', (registro_id,))
        
        registro = self.cursor.fetchone()
        cliente_id, nombre, direccion, contacto, info_cliente, link_maps, estatus, fecha = registro
        
        # Frame principal con scroll
        main_frame = tk.Frame(ventana, bg="#fcfcf9")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Título
        tk.Label(
            main_frame,
            text=f"📋 Registro - {nombre}",
            font=("Arial", 18, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        ).pack(pady=(0, 20))
        
        # Canvas con scroll
        canvas = tk.Canvas(main_frame, bg="#fcfcf9")
        scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg="#fcfcf9")
        
        scrollable.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Información del cliente
        frame_info = tk.LabelFrame(
            scrollable,
            text="Información del Cliente",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            padx=20,
            pady=15
        )
        frame_info.pack(fill=tk.X, padx=10, pady=10)
        
        tk.Label(frame_info, text=f"ID: {cliente_id}", font=("Arial", 11), bg="#fffffe", anchor="w").pack(fill=tk.X, pady=2)
        tk.Label(frame_info, text=f"Nombre: {nombre}", font=("Arial", 11), bg="#fffffe", anchor="w").pack(fill=tk.X, pady=2)
        tk.Label(frame_info, text=f"Dirección: {direccion or 'N/A'}", font=("Arial", 11), bg="#fffffe", anchor="w").pack(fill=tk.X, pady=2)
        tk.Label(frame_info, text=f"Contacto: {contacto or 'N/A'}", font=("Arial", 11), bg="#fffffe", anchor="w").pack(fill=tk.X, pady=2)
        tk.Label(frame_info, text=f"Fecha: {fecha}", font=("Arial", 11), bg="#fffffe", anchor="w").pack(fill=tk.X, pady=2)
        
        if info_cliente:
            tk.Label(frame_info, text=f"Info adicional: {info_cliente}", font=("Arial", 10), bg="#fffffe", anchor="w", wraplength=700).pack(fill=tk.X, pady=2)
        
        if link_maps:
            btn_maps = tk.Button(
                frame_info,
                text="🗺️ Abrir en Google Maps",
                command=lambda: webbrowser.open(link_maps),
                font=("Arial", 10),
                bg="#21808d",
                fg="#fcfcf9",
                cursor="hand2",
                relief="flat"
            )
            btn_maps.pack(pady=10)
        
        # Alfombras
        frame_alfombras = tk.LabelFrame(
            scrollable,
            text="Alfombras del Registro",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            padx=20,
            pady=15
        )
        frame_alfombras.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.cursor.execute('''
            SELECT id, medida, precio, imagen
            FROM alfombras
            WHERE registro_id = ?
        ''', (registro_id,))
        
        alfombras = self.cursor.fetchall()
        
        for i, (alf_id, medida, precio, imagen_bytes) in enumerate(alfombras, 1):
            frame_alf = tk.Frame(frame_alfombras, bg="#f5f5f5", relief="solid", bd=1)
            frame_alf.pack(fill=tk.X, pady=5)
            
            # Imagen
            if imagen_bytes:
                try:
                    imagen = Image.open(io.BytesIO(imagen_bytes))
                    imagen.thumbnail((150, 150))
                    foto = ImageTk.PhotoImage(imagen)
                    
                    label_img = tk.Label(frame_alf, image=foto, bg="#f5f5f5", cursor="hand2")
                    label_img.image = foto
                    label_img.pack(side=tk.LEFT, padx=10, pady=10)
                    
                    # Click para ampliar
                    label_img.bind("<Button-1>", lambda e, img_b=imagen_bytes: self.mostrar_imagen_grande(img_b))
                except:
                    tk.Label(frame_alf, text="Sin imagen", bg="#f5f5f5", width=20, height=8).pack(side=tk.LEFT, padx=10, pady=10)
            
            # Info
            info_alf = tk.Frame(frame_alf, bg="#f5f5f5")
            info_alf.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=10)
            
            tk.Label(info_alf, text=f"Alfombra #{i}", font=("Arial", 11, "bold"), bg="#f5f5f5").pack(anchor="w")
            tk.Label(info_alf, text=f"Medida: {medida}", font=("Arial", 10), bg="#f5f5f5").pack(anchor="w")
            tk.Label(info_alf, text=f"Precio: ${precio:.2f}", font=("Arial", 10, "bold"), bg="#f5f5f5", fg="#21808d").pack(anchor="w")
        
        # Cambiar estatus
        frame_estatus = tk.LabelFrame(
            scrollable,
            text="Cambiar Estatus",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            padx=20,
            pady=15
        )
        frame_estatus.pack(fill=tk.X, padx=10, pady=10)
        
        tk.Label(
            frame_estatus,
            text=f"Estatus actual: {estatus}",
            font=("Arial", 11, "bold"),
            bg="#fffffe",
            fg="#13343b"
        ).pack(pady=10)
        
        var_estatus = tk.StringVar(value=estatus)
        
        for est in ['En Proceso', 'En Proceso de Entrega', 'Entregada']:
            rb = tk.Radiobutton(
                frame_estatus,
                text=est,
                variable=var_estatus,
                value=est,
                font=("Arial", 10),
                bg="#fffffe"
            )
            rb.pack(anchor="w", padx=20, pady=2)
        
        def actualizar_estatus():
            nuevo_estatus = var_estatus.get()
            try:
                self.cursor.execute(
                    "UPDATE registros SET estatus = ? WHERE id = ?",
                    (nuevo_estatus, registro_id)
                )
                self.conn.commit()
                messagebox.showinfo("Éxito", f"Estatus actualizado a: {nuevo_estatus}")
                ventana.destroy()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo actualizar: {str(e)}")
        
        btn_actualizar = tk.Button(
            frame_estatus,
            text="💾 Guardar Estatus",
            command=actualizar_estatus,
            font=("Arial", 11, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_actualizar.pack(pady=15)
        
        # Botón cerrar
        btn_cerrar = tk.Button(
            main_frame,
            text="❌ Cerrar",
            command=ventana.destroy,
            font=("Arial", 11),
            bg="#a87b40",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_cerrar.pack(pady=10)
    
    def mostrar_imagen_grande(self, imagen_bytes):
        """Mostrar imagen en tamaño grande"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Imagen de Alfombra")
        ventana.configure(bg="#13343b")
        
        try:
            imagen = Image.open(io.BytesIO(imagen_bytes))
            
            # Redimensionar manteniendo proporción (máximo 800x800)
            imagen.thumbnail((800, 800))
            foto = ImageTk.PhotoImage(imagen)
            
            label = tk.Label(ventana, image=foto, bg="#13343b")
            label.image = foto
            label.pack(padx=20, pady=20)
            
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo mostrar la imagen: {str(e)}")
            ventana.destroy()
    
    def ventana_registros(self):
        """Ventana de registros dividida por estatus"""
        self.limpiar_ventana()
        
        main_frame = tk.Frame(self.root, bg="#fcfcf9")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        titulo = tk.Label(
            main_frame,
            text="📋 Registros por Estatus",
            font=("Arial", 20, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        )
        titulo.pack(pady=(0, 20))
        
        # Notebook para pestañas
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill=tk.BOTH, expand=True)
        
        # Crear pestañas para cada estatus
        for estatus in ['En Proceso', 'En Proceso de Entrega', 'Entregada']:
            tab = tk.Frame(notebook, bg="#fcfcf9")
            notebook.add(tab, text=estatus)
            
            self.crear_lista_registros(tab, estatus)
        
        # Botones inferiores
        frame_botones = tk.Frame(main_frame, bg="#fcfcf9")
        frame_botones.pack(pady=20)
        
        btn_menu = tk.Button(
            frame_botones,
            text="🏠 Menú Principal",
            command=self.pantalla_principal,
            font=("Arial", 11),
            bg="#a87b40",
            fg="#fcfcf9",
            width=20,
            cursor="hand2",
            relief="flat"
        )
        btn_menu.pack()
    
    def crear_lista_registros(self, parent, estatus):
        """Crear lista de registros para un estatus específico"""
        # Frame con scroll
        frame_scroll = tk.Frame(parent, bg="#fcfcf9")
        frame_scroll.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        scrollbar = tk.Scrollbar(frame_scroll)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        canvas = tk.Canvas(frame_scroll, bg="#fcfcf9", yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=canvas.yview)
        
        frame_interno = tk.Frame(canvas, bg="#fcfcf9")
        canvas.create_window((0, 0), window=frame_interno, anchor="nw")
        
        frame_interno.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        # Obtener registros
        self.cursor.execute('''
            SELECT r.id, r.cliente_id, c.nombre, r.estatus, r.fecha,
                   COUNT(a.id) as num_alfombras, SUM(a.precio) as total
            FROM registros r
            JOIN clientes c ON r.cliente_id = c.id
            LEFT JOIN alfombras a ON r.id = a.registro_id
            WHERE r.estatus = ?
            GROUP BY r.id
            ORDER BY r.fecha DESC
        ''', (estatus,))
        
        registros = self.cursor.fetchall()
        
        if not registros:
            tk.Label(
                frame_interno,
                text=f"No hay registros con estatus: {estatus}",
                font=("Arial", 12),
                bg="#fcfcf9",
                fg="#626c71"
            ).pack(pady=50)
        else:
            for reg in registros:
                self.mostrar_tarjeta_registro_estatus(frame_interno, reg)
    
    def mostrar_tarjeta_registro_estatus(self, parent, registro):
        """Mostrar tarjeta de registro"""
        reg_id, cliente_id, nombre, estatus, fecha, num_alf, total = registro
        
        frame = tk.Frame(parent, bg="#fffffe", relief="solid", bd=1, cursor="hand2")
        frame.pack(fill=tk.X, padx=10, pady=5)
        
        frame.bind("<Button-1>", lambda e: self.ver_detalle_registro(reg_id))
        
        info_frame = tk.Frame(frame, bg="#fffffe")
        info_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=15, pady=10)
        
        tk.Label(
            info_frame,
            text=f"Cliente: {nombre} (ID: {cliente_id})",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            fg="#13343b",
            anchor="w"
        ).pack(fill=tk.X)
        
        tk.Label(
            info_frame,
            text=f"Fecha: {fecha} | Alfombras: {num_alf} | Total: ${total:.2f}",
            font=("Arial", 10),
            bg="#fffffe",
            fg="#626c71",
            anchor="w"
        ).pack(fill=tk.X)
        
        # Hacer clickeable
        for widget in frame.winfo_children():
            widget.bind("<Button-1>", lambda e: self.ver_detalle_registro(reg_id))
            for child in widget.winfo_children():
                child.bind("<Button-1>", lambda e: self.ver_detalle_registro(reg_id))
    
    def ventana_historial(self):
        """Ventana de historial (solo entregadas)"""
        self.limpiar_ventana()
        
        main_frame = tk.Frame(self.root, bg="#fcfcf9")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        titulo = tk.Label(
            main_frame,
            text="📜 Historial - Alfombras Entregadas",
            font=("Arial", 20, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        )
        titulo.pack(pady=(0, 20))
        
        # Frame de registros con scroll
        frame_scroll = tk.Frame(main_frame, bg="#fcfcf9")
        frame_scroll.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = tk.Scrollbar(frame_scroll)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        canvas = tk.Canvas(frame_scroll, bg="#fcfcf9", yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=canvas.yview)
        
        frame_interno = tk.Frame(canvas, bg="#fcfcf9")
        canvas.create_window((0, 0), window=frame_interno, anchor="nw")
        
        frame_interno.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        # Obtener registros entregados
        self.cursor.execute('''
            SELECT r.id, r.cliente_id, c.nombre, r.fecha,
                   COUNT(a.id) as num_alfombras, SUM(a.precio) as total
            FROM registros r
            JOIN clientes c ON r.cliente_id = c.id
            LEFT JOIN alfombras a ON r.id = a.registro_id
            WHERE r.estatus = 'Entregada'
            GROUP BY r.id
            ORDER BY r.fecha DESC
        ''')
        
        registros = self.cursor.fetchall()
        
        if not registros:
            tk.Label(
                frame_interno,
                text="No hay alfombras entregadas en el historial",
                font=("Arial", 14),
                bg="#fcfcf9",
                fg="#626c71"
            ).pack(pady=50)
        else:
            for reg in registros:
                reg_id, cliente_id, nombre, fecha, num_alf, total = reg
                
                frame = tk.Frame(frame_interno, bg="#fffffe", relief="solid", bd=1, cursor="hand2")
                frame.pack(fill=tk.X, padx=10, pady=5)
                
                frame.bind("<Button-1>", lambda e, r=reg_id: self.ver_detalle_registro(r))
                
                info_frame = tk.Frame(frame, bg="#fffffe")
                info_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)
                
                tk.Label(
                    info_frame,
                    text=f"Cliente: {nombre} (ID: {cliente_id})",
                    font=("Arial", 12, "bold"),
                    bg="#fffffe",
                    fg="#13343b",
                    anchor="w"
                ).pack(fill=tk.X)
                
                tk.Label(
                    info_frame,
                    text=f"Fecha: {fecha} | Alfombras: {num_alf} | Total: ${total:.2f}",
                    font=("Arial", 10),
                    bg="#fffffe",
                    fg="#626c71",
                    anchor="w"
                ).pack(fill=tk.X)
                
                tk.Label(
                    info_frame,
                    text="✓ ENTREGADA",
                    font=("Arial", 9, "bold"),
                    bg="#fffffe",
                    fg="#21808d",
                    anchor="w"
                ).pack(fill=tk.X)
        
        # Botón menú principal
        btn_menu = tk.Button(
            main_frame,
            text="🏠 Menú Principal",
            command=self.pantalla_principal,
            font=("Arial", 11),
            bg="#a87b40",
            fg="#fcfcf9",
            width=20,
            cursor="hand2",
            relief="flat"
        )
        btn_menu.pack(pady=20)
    
    def ventana_ganancias(self):
        """Ventana de ganancias semanales y mensuales"""
        self.limpiar_ventana()
        
        main_frame = tk.Frame(self.root, bg="#fcfcf9")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        titulo = tk.Label(
            main_frame,
            text="💰 Ganancias",
            font=("Arial", 20, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        )
        titulo.pack(pady=(0, 20))
        
        # Notebook para semana y mes
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill=tk.BOTH, expand=True)
        
        # Pestaña Semanal
        tab_semana = tk.Frame(notebook, bg="#fcfcf9")
        notebook.add(tab_semana, text="Semana Actual")
        self.mostrar_ganancias_periodo(tab_semana, "semana")
        
        # Pestaña Mensual
        tab_mes = tk.Frame(notebook, bg="#fcfcf9")
        notebook.add(tab_mes, text="Mes Actual")
        self.mostrar_ganancias_periodo(tab_mes, "mes")
        
        # Botones
        frame_botones = tk.Frame(main_frame, bg="#fcfcf9")
        frame_botones.pack(pady=20)
        
        btn_exportar = tk.Button(
            frame_botones,
            text="📊 Exportar Semana a Excel",
            command=self.exportar_semana_excel,
            font=("Arial", 11, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            width=25,
            cursor="hand2",
            relief="flat"
        )
        btn_exportar.pack(side=tk.LEFT, padx=5)
        
        btn_menu = tk.Button(
            frame_botones,
            text="🏠 Menú Principal",
            command=self.pantalla_principal,
            font=("Arial", 11),
            bg="#a87b40",
            fg="#fcfcf9",
            width=20,
            cursor="hand2",
            relief="flat"
        )
        btn_menu.pack(side=tk.LEFT, padx=5)
    
    def mostrar_ganancias_periodo(self, parent, periodo):
        """Mostrar ganancias de un período"""
        hoy = datetime.now()
        
        if periodo == "semana":
            # Inicio de semana (lunes)
            inicio = hoy - timedelta(days=hoy.weekday())
            titulo_periodo = f"Semana del {inicio.strftime('%d/%m/%Y')} al {hoy.strftime('%d/%m/%Y')}"
        else:  # mes
            inicio = hoy.replace(day=1)
            titulo_periodo = hoy.strftime("%B %Y")
        
        # Frame con scroll
        frame_scroll = tk.Frame(parent, bg="#fcfcf9")
        frame_scroll.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        tk.Label(
            frame_scroll,
            text=titulo_periodo,
            font=("Arial", 14, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        ).pack(pady=10)
        
        scrollbar = tk.Scrollbar(frame_scroll)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        canvas = tk.Canvas(frame_scroll, bg="#fcfcf9", yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=canvas.yview)
        
        frame_interno = tk.Frame(canvas, bg="#fcfcf9")
        canvas.create_window((0, 0), window=frame_interno, anchor="nw")
        
        frame_interno.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        # Obtener registros del período
        self.cursor.execute('''
            SELECT r.fecha, c.nombre, c.contacto, r.cliente_id,
                   COUNT(a.id) as num_alfombras, SUM(a.precio) as total
            FROM registros r
            JOIN clientes c ON r.cliente_id = c.id
            LEFT JOIN alfombras a ON r.id = a.registro_id
            WHERE r.fecha >= ?
            GROUP BY r.id
            ORDER BY r.fecha DESC
        ''', (inicio.strftime("%Y-%m-%d"),))
        
        registros = self.cursor.fetchall()
        
        if not registros:
            tk.Label(
                frame_interno,
                text=f"No hay ventas en este {periodo}",
                font=("Arial", 12),
                bg="#fcfcf9",
                fg="#626c71"
            ).pack(pady=50)
        else:
            total_periodo = 0
            
            for reg in registros:
                fecha, nombre, contacto, cliente_id, num_alf, total = reg
                total_periodo += total or 0
                
                frame_reg = tk.Frame(frame_interno, bg="#fffffe", relief="solid", bd=1)
                frame_reg.pack(fill=tk.X, padx=10, pady=5)
                
                info = tk.Frame(frame_reg, bg="#fffffe")
                info.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)
                
                tk.Label(
                    info,
                    text=f"Cliente: {nombre} (ID: {cliente_id})",
                    font=("Arial", 11, "bold"),
                    bg="#fffffe",
                    anchor="w"
                ).pack(fill=tk.X)
                
                tk.Label(
                    info,
                    text=f"Contacto: {contacto or 'N/A'}",
                    font=("Arial", 9),
                    bg="#fffffe",
                    fg="#626c71",
                    anchor="w"
                ).pack(fill=tk.X)
                
                tk.Label(
                    info,
                    text=f"Fecha: {fecha} | Alfombras: {num_alf}",
                    font=("Arial", 9),
                    bg="#fffffe",
                    fg="#626c71",
                    anchor="w"
                ).pack(fill=tk.X)
                
                tk.Label(
                    info,
                    text=f"Total: ${total:.2f}",
                    font=("Arial", 11, "bold"),
                    bg="#fffffe",
                    fg="#21808d",
                    anchor="w"
                ).pack(fill=tk.X)
            
            # Total del período
            frame_total = tk.Frame(frame_interno, bg="#21808d", relief="solid", bd=2)
            frame_total.pack(fill=tk.X, padx=10, pady=20)
            
            tk.Label(
                frame_total,
                text=f"TOTAL {periodo.upper()}: ${total_periodo:.2f}",
                font=("Arial", 16, "bold"),
                bg="#21808d",
                fg="#fcfcf9"
            ).pack(padx=20, pady=15)
    
    def exportar_semana_excel(self):
        """Exportar ganancias de la semana a Excel"""
        hoy = datetime.now()
        inicio_semana = hoy - timedelta(days=hoy.weekday())
        
        archivo = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"ganancias_semana_{inicio_semana.strftime('%Y%m%d')}.xlsx"
        )
        
        if not archivo:
            return
        
        try:
            self.cursor.execute('''
                SELECT r.fecha, c.nombre, c.contacto,
                       COUNT(a.id) as num_alfombras, SUM(a.precio) as total
                FROM registros r
                JOIN clientes c ON r.cliente_id = c.id
                LEFT JOIN alfombras a ON r.id = a.registro_id
                WHERE r.fecha >= ?
                GROUP BY r.id
                ORDER BY r.fecha DESC
            ''', (inicio_semana.strftime("%Y-%m-%d"),))
            
            registros = self.cursor.fetchall()
            
            # Crear Excel
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Ganancias Semana"
            
            # Encabezados
            headers = ["Fecha", "Cliente", "Contacto", "Alfombras", "Total"]
            ws.append(headers)
            
            for cell in ws[1]:
                cell.font = Font(bold=True, size=12)
                cell.fill = PatternFill(start_color="21808d", end_color="21808d", fill_type="solid")
            
            # Datos
            total_semanal = 0
            for reg in registros:
                fecha, nombre, contacto, num_alf, total = reg
                total_semanal += total or 0
                ws.append([fecha, nombre, contacto or "N/A", num_alf, f"${total:.2f}"])
            
            # Total
            ws.append([])
            ws.append(["", "", "", "TOTAL:", f"${total_semanal:.2f}"])
            
            # Ajustar columnas
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                ws.column_dimensions[column_letter].width = min(max_length + 2, 50)
            
            wb.save(archivo)
            messagebox.showinfo("Éxito", f"Archivo exportado:\n{archivo}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error al exportar: {str(e)}")
    
    def ventana_clientes(self):
        """Ventana de gestión de clientes"""
        self.limpiar_ventana()
        
        main_frame = tk.Frame(self.root, bg="#fcfcf9")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        titulo = tk.Label(
            main_frame,
            text="👥 Gestión de Clientes",
            font=("Arial", 20, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        )
        titulo.pack(pady=(0, 20))
        
        # Botón crear nuevo cliente
        btn_nuevo = tk.Button(
            main_frame,
            text="➕ Crear Nuevo Cliente",
            command=self.crear_cliente_ventana,
            font=("Arial", 12, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_nuevo.pack(pady=10)
        
        # Lista de clientes
        frame_lista = tk.Frame(main_frame, bg="#fcfcf9")
        frame_lista.pack(fill=tk.BOTH, expand=True, pady=10)
        
        scrollbar = tk.Scrollbar(frame_lista)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        canvas = tk.Canvas(frame_lista, bg="#fcfcf9", yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=canvas.yview)
        
        frame_interno = tk.Frame(canvas, bg="#fcfcf9")
        canvas.create_window((0, 0), window=frame_interno, anchor="nw")
        
        frame_interno.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        # Obtener clientes
        self.cursor.execute("SELECT id, nombre, direccion, contacto, fecha_registro FROM clientes ORDER BY nombre")
        clientes = self.cursor.fetchall()
        
        if not clientes:
            tk.Label(
                frame_interno,
                text="No hay clientes registrados",
                font=("Arial", 14),
                bg="#fcfcf9",
                fg="#626c71"
            ).pack(pady=50)
        else:
            for cliente in clientes:
                self.mostrar_tarjeta_cliente(frame_interno, cliente)
        
        # Botón menú
        btn_menu = tk.Button(
            main_frame,
            text="🏠 Menú Principal",
            command=self.pantalla_principal,
            font=("Arial", 11),
            bg="#a87b40",
            fg="#fcfcf9",
            width=20,
            cursor="hand2",
            relief="flat"
        )
        btn_menu.pack(pady=20)
    
    def mostrar_tarjeta_cliente(self, parent, cliente):
        """Mostrar tarjeta de cliente"""
        cliente_id, nombre, direccion, contacto, fecha_reg = cliente
        
        frame = tk.Frame(parent, bg="#fffffe", relief="solid", bd=1)
        frame.pack(fill=tk.X, padx=10, pady=5)
        
        info = tk.Frame(frame, bg="#fffffe")
        info.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=15, pady=10)
        
        tk.Label(
            info,
            text=f"ID: {cliente_id} - {nombre}",
            font=("Arial", 12, "bold"),
            bg="#fffffe",
            fg="#13343b",
            anchor="w"
        ).pack(fill=tk.X)
        
        tk.Label(
            info,
            text=f"Dirección: {direccion or 'N/A'}",
            font=("Arial", 10),
            bg="#fffffe",
            fg="#626c71",
            anchor="w"
        ).pack(fill=tk.X)
        
        tk.Label(
            info,
            text=f"Contacto: {contacto or 'N/A'}",
            font=("Arial", 10),
            bg="#fffffe",
            fg="#626c71",
            anchor="w"
        ).pack(fill=tk.X)
        
        tk.Label(
            info,
            text=f"Registro: {fecha_reg}",
            font=("Arial", 9),
            bg="#fffffe",
            fg="#626c71",
            anchor="w"
        ).pack(fill=tk.X)
        
        # Botón editar
        btn_editar = tk.Button(
            frame,
            text="✏️ Editar",
            command=lambda: self.editar_cliente(cliente_id),
            font=("Arial", 10),
            bg="#626c71",
            fg="#f5f5f5",
            cursor="hand2",
            relief="flat"
        )
        btn_editar.pack(side=tk.RIGHT, padx=15, pady=10)
    
    def crear_cliente_ventana(self):
        """Ventana para crear nuevo cliente"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Crear Nuevo Cliente")
        ventana.geometry("450x400")
        ventana.configure(bg="#fcfcf9")
        
        tk.Label(
            ventana,
            text="Crear Nuevo Cliente",
            font=("Arial", 16, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        ).pack(pady=20)
        
        frame_form = tk.Frame(ventana, bg="#fcfcf9")
        frame_form.pack(padx=40, pady=10, fill=tk.BOTH, expand=True)
        
        # ID
        tk.Label(frame_form, text="ID (4 dígitos):", font=("Arial", 11, "bold"), bg="#fcfcf9").grid(row=0, column=0, sticky="w", pady=10)
        entry_id = tk.Entry(frame_form, font=("Arial", 11), width=30)
        entry_id.grid(row=0, column=1, pady=10, padx=10)
        
        # Nombre
        tk.Label(frame_form, text="Nombre Completo:", font=("Arial", 11, "bold"), bg="#fcfcf9").grid(row=1, column=0, sticky="w", pady=10)
        entry_nombre = tk.Entry(frame_form, font=("Arial", 11), width=30)
        entry_nombre.grid(row=1, column=1, pady=10, padx=10)
        
        # Dirección
        tk.Label(frame_form, text="Dirección:", font=("Arial", 11, "bold"), bg="#fcfcf9").grid(row=2, column=0, sticky="w", pady=10)
        entry_dir = tk.Entry(frame_form, font=("Arial", 11), width=30)
        entry_dir.grid(row=2, column=1, pady=10, padx=10)
        
        # Contacto
        tk.Label(frame_form, text="Contacto:", font=("Arial", 11, "bold"), bg="#fcfcf9").grid(row=3, column=0, sticky="w", pady=10)
        entry_cont = tk.Entry(frame_form, font=("Arial", 11), width=30)
        entry_cont.grid(row=3, column=1, pady=10, padx=10)
        
        def guardar():
            cliente_id = entry_id.get().strip()
            nombre = entry_nombre.get().strip()
            direccion = entry_dir.get().strip()
            contacto = entry_cont.get().strip()
            
            if not cliente_id or len(cliente_id) != 4 or not cliente_id.isdigit():
                messagebox.showerror("Error", "El ID debe ser de 4 dígitos numéricos")
                return
            
            if not nombre:
                messagebox.showerror("Error", "El nombre es obligatorio")
                return
            
            try:
                self.cursor.execute(
                    "INSERT INTO clientes (id, nombre, direccion, contacto, fecha_registro) VALUES (?, ?, ?, ?, ?)",
                    (cliente_id, nombre, direccion, contacto, datetime.now().strftime("%Y-%m-%d"))
                )
                self.conn.commit()
                messagebox.showinfo("Éxito", "Cliente creado correctamente")
                ventana.destroy()
                self.ventana_clientes()  # Actualizar lista
            except sqlite3.IntegrityError:
                messagebox.showerror("Error", f"Ya existe un cliente con el ID: {cliente_id}")
        
        btn_guardar = tk.Button(
            ventana,
            text="💾 Guardar Cliente",
            command=guardar,
            font=("Arial", 12, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_guardar.pack(pady=20)
    
    def editar_cliente(self, cliente_id):
        """Editar datos de un cliente"""
        # Obtener datos actuales
        self.cursor.execute(
            "SELECT nombre, direccion, contacto FROM clientes WHERE id = ?",
            (cliente_id,)
        )
        datos = self.cursor.fetchone()
        
        if not datos:
            messagebox.showerror("Error", "Cliente no encontrado")
            return
        
        nombre_actual, dir_actual, cont_actual = datos
        
        ventana = tk.Toplevel(self.root)
        ventana.title(f"Editar Cliente - {cliente_id}")
        ventana.geometry("450x350")
        ventana.configure(bg="#fcfcf9")
        
        tk.Label(
            ventana,
            text=f"Editar Cliente ID: {cliente_id}",
            font=("Arial", 16, "bold"),
            bg="#fcfcf9",
            fg="#13343b"
        ).pack(pady=20)
        
        frame_form = tk.Frame(ventana, bg="#fcfcf9")
        frame_form.pack(padx=40, pady=10, fill=tk.BOTH, expand=True)
        
        # Nombre
        tk.Label(frame_form, text="Nombre Completo:", font=("Arial", 11, "bold"), bg="#fcfcf9").grid(row=0, column=0, sticky="w", pady=10)
        entry_nombre = tk.Entry(frame_form, font=("Arial", 11), width=30)
        entry_nombre.insert(0, nombre_actual)
        entry_nombre.grid(row=0, column=1, pady=10, padx=10)
        
        # Dirección
        tk.Label(frame_form, text="Dirección:", font=("Arial", 11, "bold"), bg="#fcfcf9").grid(row=1, column=0, sticky="w", pady=10)
        entry_dir = tk.Entry(frame_form, font=("Arial", 11), width=30)
        entry_dir.insert(0, dir_actual or "")
        entry_dir.grid(row=1, column=1, pady=10, padx=10)
        
        # Contacto
        tk.Label(frame_form, text="Contacto:", font=("Arial", 11, "bold"), bg="#fcfcf9").grid(row=2, column=0, sticky="w", pady=10)
        entry_cont = tk.Entry(frame_form, font=("Arial", 11), width=30)
        entry_cont.insert(0, cont_actual or "")
        entry_cont.grid(row=2, column=1, pady=10, padx=10)
        
        def actualizar():
            nombre = entry_nombre.get().strip()
            direccion = entry_dir.get().strip()
            contacto = entry_cont.get().strip()
            
            if not nombre:
                messagebox.showerror("Error", "El nombre es obligatorio")
                return
            
            try:
                self.cursor.execute(
                    "UPDATE clientes SET nombre = ?, direccion = ?, contacto = ? WHERE id = ?",
                    (nombre, direccion, contacto, cliente_id)
                )
                self.conn.commit()
                messagebox.showinfo("Éxito", "Cliente actualizado correctamente")
                ventana.destroy()
                self.ventana_clientes()  # Actualizar lista
            except Exception as e:
                messagebox.showerror("Error", f"Error al actualizar: {str(e)}")
        
        btn_actualizar = tk.Button(
            ventana,
            text="💾 Actualizar Cliente",
            command=actualizar,
            font=("Arial", 12, "bold"),
            bg="#21808d",
            fg="#fcfcf9",
            cursor="hand2",
            relief="flat"
        )
        btn_actualizar.pack(pady=20)
    
    def __del__(self):
        """Cerrar conexión a base de datos"""
        if hasattr(self, 'conn'):
            self.conn.close()

# Ejecutar aplicación
if __name__ == "__main__":
    root = tk.Tk()
    app = SistemaAlfombrasAvanzado(root)
    root.mainloop()
