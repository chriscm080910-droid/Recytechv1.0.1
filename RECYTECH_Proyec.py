"""
RECYTECH
Sistema de Recolección de Botellas PET
Proyecto escolar desarrollado con Python, Tkinter, SQLite y OpenPyXL.

Instalación de dependencia:
    pip install openpyxl

Archivos que se generan automáticamente:
    recytech.db
    RECYTECH_Registro.xlsx
"""

import tkinter as tk

from tkinter import ttk, messagebox, filedialog
import sqlite3
import csv
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    EXCEL_DISPONIBLE = True

except ImportError:
    EXCEL_DISPONIBLE = False


# ============================================================
# CONFIGURACIÓN GENERAL DEL SISTEMA
# ============================================================

NOMBRE_PROYECTO = "RECYTECH"
SUBTITULO = "Sistema inteligente de recolección de botellas PET"
DB_NAME = "recytech.db"
EXCEL_NAME = "RECYTECH_Registro.xlsx"
META_BOTELLAS = 120

VERDE_OSCURO = "#123B32"
VERDE = "#16834A"
VERDE_CLARO = "#E5F5EC"
TURQUESA = "#16A6A1"
BLANCO = "#FFFFFF"
GRAFITO = "#24332F"
GRIS = "#64736D"
ROJO = "#C94141"
NARANJA = "#E68A28"


class RecyTechApp:
    """Controla la base de datos, la interfaz y los reportes."""

    def __init__(self, root):
        self.root = root
        self.root.title(f"{NOMBRE_PROYECTO} | Gestión de reciclaje escolar")
        self.root.geometry("1380x820")
        self.root.minsize(1100, 700)
        self.root.configure(bg=VERDE_CLARO)

        self.carpeta_proyecto = Path(__file__).resolve().parent

        self.ruta_db = self.carpeta_proyecto / DB_NAME
        self.ruta_excel = self.carpeta_proyecto / EXCEL_NAME
        self.matricula_actual = None

        self.configurar_estilos()
        self.crear_bd()
        self.crear_interfaz()
        self.cargar_grupos_combobox()
        self.actualizar_todo()

        if EXCEL_DISPONIBLE:
            self.sincronizar_excel()
        else:
            self.root.after(
                700,
                lambda: messagebox.showwarning(
                    "Excel no disponible",
                    "Para generar el archivo Excel instala OpenPyXL:\n\n"
                    "pip install openpyxl"
                )
            )

    # ========================================================
    # BASE DE DATOS
    # ========================================================

    def conectar(self):
        """Abre una conexión con la base de datos."""
        conn = sqlite3.connect(self.ruta_db)
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def crear_bd(self):
        """Crea las tablas necesarias si todavía no existen."""
        with self.conectar() as conn:
            cursor = conn.cursor()

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS alumnos (
                    matricula TEXT PRIMARY KEY,
                    nombre TEXT NOT NULL,
                    grupo TEXT NOT NULL
                )
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS entregas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    matricula TEXT NOT NULL,
                    botellas INTEGER NOT NULL CHECK(botellas > 0),
                    fecha TEXT NOT NULL,
                    FOREIGN KEY (matricula)
                    REFERENCES alumnos(matricula)
                )
            """)

            cursor.execute("""
                CREATE INDEX IF NOT EXISTS idx_entregas_matricula
                ON entregas(matricula)
            """)

    def consultar_total(self, matricula):
        """Devuelve el total de botellas entregadas por un alumno."""
        with self.conectar() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT COALESCE(SUM(botellas), 0)
                FROM entregas
                WHERE matricula = ?
            """, (matricula,))
            return int(cursor.fetchone()[0])

    def obtener_estadisticas(self):
        """Calcula los indicadores generales del sistema."""
        with self.conectar() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM alumnos")
            alumnos = cursor.fetchone()[0]

            cursor.execute("SELECT COALESCE(SUM(botellas), 0) FROM entregas")
            botellas = cursor.fetchone()[0]

            cursor.execute("""
                SELECT COUNT(*)
                FROM (
                    SELECT a.matricula
                    FROM alumnos a
                    LEFT JOIN entregas e ON a.matricula = e.matricula
                    GROUP BY a.matricula
                    HAVING COALESCE(SUM(e.botellas), 0) >= ?
                )
            """, (META_BOTELLAS,))
            cumplidos = cursor.fetchone()[0]

        return alumnos, int(botellas), cumplidos

    # ========================================================
    # ESTILOS DE TKINTER
    # ========================================================

    def configurar_estilos(self):
        """Define la apariencia de los elementos ttk."""
        estilo = ttk.Style()
        estilo.theme_use("clam")

        estilo.configure(
            "Treeview",
            background=BLANCO,
            foreground=GRAFITO,
            rowheight=29,
            fieldbackground=BLANCO,
            font=("Segoe UI", 9)
        )
        estilo.configure(
            "Treeview.Heading",
            background=VERDE_OSCURO,
            foreground=BLANCO,
            font=("Segoe UI", 9, "bold"),
            padding=7
        )
        estilo.map(
            "Treeview",
            background=[("selected", TURQUESA)],
            foreground=[("selected", BLANCO)]
        )
        estilo.configure(
            "TCombobox",
            padding=5,
            fieldbackground=BLANCO
        )
        estilo.configure(
            "TSeparator",
            background="#C7DDD0"
        )

    def crear_boton(self, padre, texto, comando, color=VERDE, ancho=18):
        """Crea botones con el estilo visual de RECYTECH."""
        return tk.Button(
            padre,
            text=texto,
            command=comando,
            bg=color,
            fg=BLANCO,
            activebackground=VERDE_OSCURO,
            activeforeground=BLANCO,
            relief="flat",
            bd=0,
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=8,
            width=ancho
        )

    def crear_entrada(self, padre, ancho=24):
        """Crea un campo de texto uniforme."""
        return tk.Entry(
            padre,
            width=ancho,
            font=("Segoe UI", 10),
            relief="solid",
            bd=1,
            highlightthickness=1,
            highlightbackground="#C7DDD0",
            highlightcolor=TURQUESA
        )

    def crear_titulo_seccion(self, padre, texto):
        """Agrega una franja de título a una sección."""
        franja = tk.Frame(padre, bg=VERDE_OSCURO)
        franja.pack(fill="x")
        tk.Label(
            franja,
            text=texto,
            bg=VERDE_OSCURO,
            fg=BLANCO,
            font=("Segoe UI", 11, "bold"),
            padx=12,
            pady=10
        ).pack(anchor="w")
        return franja

    # ========================================================
    # ESTRUCTURA PRINCIPAL DE LA INTERFAZ
    # ========================================================

    def crear_interfaz(self):
        """Construye el encabezado, menú y paneles principales."""
        encabezado = tk.Frame(self.root, bg=VERDE_OSCURO, height=125)
        encabezado.pack(fill="x")
        encabezado.pack_propagate(False)

        logo = tk.Canvas(
            encabezado,
            width=95,
            height=95,
            bg=VERDE_OSCURO,
            highlightthickness=0
        )
        logo.pack(side="left", padx=(20, 5), pady=12)
        self.dibujar_logo(logo)

        textos = tk.Frame(encabezado, bg=VERDE_OSCURO)
        textos.pack(side="left", pady=23)

        tk.Label(
            textos,
            text="RECYTECH",
            bg=VERDE_OSCURO,
            fg=BLANCO,
            font=("Segoe UI", 27, "bold")
        ).pack(anchor="w")

        tk.Label(
            textos,
            text="RECICLA  •  REGISTRA  •  CUIDA EL PLANETA",
            bg=VERDE_OSCURO,
            fg="#A9E7C5",
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w")

        meta = tk.Frame(
            encabezado,
            bg="#1C5748",
            highlightbackground="#4CA889",
            highlightthickness=1
        )
        meta.pack(side="right", padx=25, pady=27)

        tk.Label(
            meta,
            text="META INDIVIDUAL",
            bg="#1C5748",
            fg="#BDEDD5",
            font=("Segoe UI", 9, "bold")
        ).pack(padx=22, pady=(9, 0))

        tk.Label(
            meta,
            text=f"{META_BOTELLAS} BOTELLAS PET",
            bg="#1C5748",
            fg=BLANCO,
            font=("Segoe UI", 15, "bold")
        ).pack(padx=22, pady=(0, 9))

        cuerpo = tk.Frame(self.root, bg=VERDE_CLARO)
        cuerpo.pack(fill="both", expand=True, padx=14, pady=14)

        self.panel_izq = tk.Frame(
            cuerpo,
            bg=BLANCO,
            highlightbackground="#C7DDD0",
            highlightthickness=1
        )
        self.panel_izq.pack(side="left", fill="y", padx=(0, 10))

        self.panel_der = tk.Frame(
            cuerpo,
            bg=VERDE_CLARO
        )
        self.panel_der.pack(side="right", fill="both", expand=True)

        self.crear_tarjetas_estadisticas()
        self.crear_panel_alumnos()
        self.crear_panel_entregas()
        self.crear_panel_historial()
        self.crear_panel_reporte()

        pie = tk.Label(
            self.root,
            text="RECYTECH  |  Pequeñas acciones, grandes cambios",
            bg=VERDE_CLARO,
            fg=GRIS,
            font=("Segoe UI", 8)
        )
        pie.pack(pady=(0, 7))

    def dibujar_logo(self, canvas):
        canvas.delete("all")

        try:
            ruta_logo = Path(__file__).resolve().parent / "logo_recytech.png"
            imagen = tk.PhotoImage(file=str(ruta_logo))

            # Ajustar el tamaño para que quepa en el espacio del logo
            factor = max(
                1,
                (max(imagen.width(), imagen.height()) + 81) // 82
            )

            if factor > 1:
                imagen = imagen.subsample(factor, factor)

            self.logo_img = imagen

            canvas.create_image(
                47, 47,
                image=self.logo_img,
                anchor="center"
            )

        except tk.TclError:
            canvas.create_text(
                47, 47,
                text="¡♻!",
                font=("Segoe UI Symbol", 48),
                fill="#A9E7C5"
            )
    # ========================================================
    # TARJETAS DE ESTADÍSTICAS
    # ========================================================

    def crear_tarjetas_estadisticas(self):
        contenedor = tk.Frame(self.panel_der, bg=VERDE_CLARO)
        contenedor.pack(fill="x", pady=(0, 10))

        self.lbl_total_alumnos = self.crear_tarjeta(
            contenedor, "ALUMNOS REGISTRADOS", "0", VERDE
        )
        self.lbl_total_botellas = self.crear_tarjeta(
            contenedor, "BOTELLAS RECOLECTADAS", "0", TURQUESA
        )
        self.lbl_cumplidos = self.crear_tarjeta(
            contenedor, "METAS CUMPLIDAS", "0", "#39865B"
        )
        self.lbl_porcentaje = self.crear_tarjeta(
            contenedor, "AVANCE GLOBAL", "0%", "#397B78"
        )

    def crear_tarjeta(self, padre, titulo, valor, color):
        """Crea una tarjeta de indicador y devuelve su etiqueta de valor."""
        tarjeta = tk.Frame(
            padre,
            bg=BLANCO,
            highlightbackground="#C7DDD0",
            highlightthickness=1
        )
        tarjeta.pack(side="left", fill="both", expand=True, padx=4)

        tk.Frame(tarjeta, bg=color, height=5).pack(fill="x")
        tk.Label(
            tarjeta,
            text=titulo,
            bg=BLANCO,
            fg=GRIS,
            font=("Segoe UI", 8, "bold")
        ).pack(anchor="w", padx=12, pady=(9, 2))

        etiqueta = tk.Label(
            tarjeta,
            text=valor,
            bg=BLANCO,
            fg=GRAFITO,
            font=("Segoe UI", 19, "bold")
        )
        etiqueta.pack(anchor="w", padx=12, pady=(0, 9))
        return etiqueta

    def actualizar_estadisticas(self):
        """Actualiza los cuatro indicadores de la parte superior."""
        alumnos, botellas, cumplidos = self.obtener_estadisticas()
        porcentaje = min((botellas / (alumnos * META_BOTELLAS)) * 100, 100) if alumnos else 0

        self.lbl_total_alumnos.config(text=str(alumnos))
        self.lbl_total_botellas.config(text=f"{botellas:,}")
        self.lbl_cumplidos.config(text=str(cumplidos))
        self.lbl_porcentaje.config(text=f"{porcentaje:.1f}%")

    # ========================================================
    # FORMULARIO DE REGISTRO DE ALUMNOS
    # ========================================================

    def crear_panel_alumnos(self):
        panel = tk.Frame(
            self.panel_izq,
            bg=BLANCO,
            highlightbackground="#C7DDD0",
            highlightthickness=1
        )
        panel.pack(fill="x", pady=(0, 10))
        self.crear_titulo_seccion(panel, "♟  REGISTRO DE ALUMNO")

        formulario = tk.Frame(panel, bg=BLANCO)
        formulario.pack(padx=13, pady=10)

        tk.Label(
            formulario, text="Matrícula:", bg=BLANCO, fg=GRAFITO,
            font=("Segoe UI", 9, "bold")
        ).grid(row=0, column=0, sticky="w", pady=5)
        self.entry_matricula = self.crear_entrada(formulario, 23)
        self.entry_matricula.grid(row=0, column=1, padx=7, pady=5)

        tk.Label(
            formulario, text="Nombre:", bg=BLANCO, fg=GRAFITO,
            font=("Segoe UI", 9, "bold")
        ).grid(row=1, column=0, sticky="w", pady=5)
        self.entry_nombre = self.crear_entrada(formulario, 23)
        self.entry_nombre.grid(row=1, column=1, padx=7, pady=5)

        tk.Label(
            formulario, text="Grupo:", bg=BLANCO, fg=GRAFITO,
            font=("Segoe UI", 9, "bold")
        ).grid(row=2, column=0, sticky="w", pady=5)
        self.entry_grupo = self.crear_entrada(formulario, 23)
        self.entry_grupo.grid(row=2, column=1, padx=7, pady=5)

        self.crear_boton(
            formulario, "＋  Registrar alumno",
            self.registrar_alumno, VERDE, 22
        ).grid(row=3, column=0, columnspan=2, pady=(12, 4))

    # ========================================================
    # FORMULARIO DE BÚSQUEDA Y ENTREGA
    # ========================================================

    def crear_panel_entregas(self):
        panel = tk.Frame(
            self.panel_izq,
            bg=BLANCO,
            highlightbackground="#C7DDD0",
            highlightthickness=1
        )
        panel.pack(fill="x", pady=(0, 10))
        self.crear_titulo_seccion(panel, "♻  REGISTRO DE ENTREGA")

        formulario = tk.Frame(panel, bg=BLANCO)
        formulario.pack(fill="x", padx=13, pady=10)

        tk.Label(
            formulario, text="Buscar matrícula:",
            bg=BLANCO, fg=GRAFITO,
            font=("Segoe UI", 9, "bold")
        ).grid(row=0, column=0, sticky="w", pady=5)

        self.entry_buscar = self.crear_entrada(formulario, 16)
        self.entry_buscar.grid(row=0, column=1, padx=5, pady=5)

        self.crear_boton(
            formulario, "Buscar", self.buscar_alumno, TURQUESA, 9
        ).grid(row=0, column=2, padx=3)

        self.lbl_info_alumno = tk.Label(
            formulario,
            text="Alumno: todavía no seleccionado",
            bg=VERDE_CLARO,
            fg=GRAFITO,
            justify="left",
            anchor="w",
            font=("Segoe UI", 9),
            padx=8,
            pady=8
        )
        self.lbl_info_alumno.grid(
            row=1, column=0, columnspan=3, sticky="ew", pady=7
        )

        self.lbl_avance = tk.Label(
            formulario,
            text=f"Entregadas: 0  |  Pendientes: {META_BOTELLAS}  |  Avance: 0%",
            bg=BLANCO,
            fg=VERDE,
            font=("Segoe UI", 9, "bold"),
            wraplength=330
        )
        self.lbl_avance.grid(
            row=2, column=0, columnspan=3, sticky="w", pady=5
        )

        tk.Label(
            formulario, text="Botellas entregadas:",
            bg=BLANCO, fg=GRAFITO,
            font=("Segoe UI", 9, "bold")
        ).grid(row=3, column=0, sticky="w", pady=6)

        self.entry_botellas = self.crear_entrada(formulario, 16)
        self.entry_botellas.grid(row=3, column=1, padx=5, pady=6)

        self.crear_boton(
            formulario, "Registrar entrega",
            self.registrar_entrega, NARANJA, 22
        ).grid(row=4, column=0, columnspan=3, pady=(10, 2))

    def buscar_alumno(self):
        """Busca un alumno por su matrícula y muestra su avance."""
        matricula = self.entry_buscar.get().strip()

        if not matricula:
            messagebox.showwarning(
                "Dato necesario",
                "Escribe la matrícula del alumno."
            )
            return

        with self.conectar() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT matricula, nombre, grupo
                FROM alumnos
                WHERE matricula = ?
            """, (matricula,))
            alumno = cursor.fetchone()

        if not alumno:
            self.matricula_actual = None
            self.lbl_info_alumno.config(
                text="No se encontró ningún alumno con esa matrícula.",
                bg="#FCEAEA",
                fg=ROJO
            )
            self.lbl_avance.config(
                text=f"Entregadas: 0  |  Pendientes: {META_BOTELLAS}  |  Avance: 0%"
            )
            messagebox.showinfo(
                "Búsqueda",
                "La matrícula no está registrada."
            )
            return

        self.matricula_actual = alumno[0]
        total = self.consultar_total(matricula)
        pendientes = max(META_BOTELLAS - total, 0)
        avance = min((total / META_BOTELLAS) * 100, 100)

        self.lbl_info_alumno.config(
            text=f"Alumno: {alumno[1]}\nGrupo: {alumno[2]}  |  Matrícula: {alumno[0]}",
            bg=VERDE_CLARO,
            fg=GRAFITO
        )
        self.lbl_avance.config(
            text=f"Entregadas: {total}  |  Pendientes: {pendientes}  |  Avance: {avance:.1f}%"
        )
        self.cargar_historial_alumno(matricula)

    # ========================================================
    # REGISTRO Y ELIMINACIÓN DE ALUMNOS
    # ========================================================

    def registrar_alumno(self):
        """Valida y guarda un nuevo alumno."""
        matricula = self.entry_matricula.get().strip()
        nombre = self.entry_nombre.get().strip()
        grupo = self.entry_grupo.get().strip()

        if not matricula or not nombre or not grupo:
            messagebox.showwarning(
                "Campos incompletos",
                "Completa matrícula, nombre y grupo."
            )
            return

        try:
            with self.conectar() as conn:
                conn.execute("""
                    INSERT INTO alumnos(matricula, nombre, grupo)
                    VALUES (?, ?, ?)
                """, (matricula, nombre, grupo))
        except sqlite3.IntegrityError:
            messagebox.showerror(
                "Matrícula duplicada",
                "Ya existe un alumno con esa matrícula."
            )
            return

        self.limpiar_campos_alumno()
        self.cargar_grupos_combobox()
        self.actualizar_todo()
        self.sincronizar_excel()
        messagebox.showinfo(
            "Registro correcto",
            f"El alumno {nombre} fue registrado."
        )

    def limpiar_campos_alumno(self):
        """Limpia el formulario de registro de alumnos."""
        self.entry_matricula.delete(0, tk.END)
        self.entry_nombre.delete(0, tk.END)
        self.entry_grupo.delete(0, tk.END)
        self.entry_matricula.focus_set()

    # ========================================================
    # REGISTRO DE ENTREGAS DE BOTELLAS
    # ========================================================

    def registrar_entrega(self):
        """Registra una entrega y sincroniza todos los reportes."""
        matricula = self.entry_buscar.get().strip()
        cantidad_texto = self.entry_botellas.get().strip()

        if not matricula or not cantidad_texto:
            messagebox.showwarning(
                "Campos incompletos",
                "Busca una matrícula e indica la cantidad de botellas."
            )
            return

        if not cantidad_texto.isdigit():
            messagebox.showerror(
                "Cantidad incorrecta",
                "La cantidad debe ser un número entero positivo."
            )
            return

        cantidad = int(cantidad_texto)
        if cantidad <= 0:
            messagebox.showerror(
                "Cantidad incorrecta",
                "Debes registrar al menos una botella."
            )
            return

        with self.conectar() as conn:
            cursor = conn.cursor()
            cursor.execute(
                "SELECT nombre FROM alumnos WHERE matricula = ?",
                (matricula,)
            )
            alumno = cursor.fetchone()

            if not alumno:
                messagebox.showerror(
                    "Alumno no registrado",
                    "Primero registra al alumno en el sistema."
                )
                return

            fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cursor.execute("""
                INSERT INTO entregas(matricula, botellas, fecha)
                VALUES (?, ?, ?)
            """, (matricula, cantidad, fecha))

        self.entry_botellas.delete(0, tk.END)
        self.buscar_alumno()
        self.actualizar_todo()
        self.sincronizar_excel()

        messagebox.showinfo(
            "Entrega registrada",
            f"Se registraron {cantidad} botellas para {alumno[0]}."
        )

    def eliminar_entrega(self):
        """Elimina la entrega seleccionada después de confirmar."""
        seleccion = self.tree_entregas.selection()

        if not seleccion:
            messagebox.showwarning(
                "Selecciona una entrega",
                "Haz clic en una fila del historial para eliminarla."
            )
            return

        datos = self.tree_entregas.item(seleccion[0], "values")
        entrega_id = datos[0]

        confirmar = messagebox.askyesno(
            "Confirmar eliminación",
            f"¿Deseas eliminar la entrega número {entrega_id}?"
        )
        if not confirmar:
            return

        with self.conectar() as conn:
            conn.execute(
                "DELETE FROM entregas WHERE id = ?",
                (entrega_id,)
            )

        self.actualizar_todo()
        self.sincronizar_excel()

        if self.entry_buscar.get().strip():
            self.buscar_alumno()

        messagebox.showinfo(
            "Entrega eliminada",
            "El historial y el archivo Excel fueron actualizados."
        )

    # ========================================================
    # TABLA DE HISTORIAL GENERAL
    # ========================================================

    def crear_panel_historial(self):
        panel = tk.Frame(
            self.panel_der,
            bg=BLANCO,
            highlightbackground="#C7DDD0",
            highlightthickness=1
        )
        panel.pack(fill="both", expand=True, pady=(0, 10))
        self.crear_titulo_seccion(panel, "◷  HISTORIAL DE ENTREGAS")

        columnas = (
            "ID", "Matrícula", "Nombre", "Grupo", "Botellas", "Fecha"
        )
        self.tree_entregas = ttk.Treeview(
            panel,
            columns=columnas,
            show="headings",
            height=8
        )

        anchos = {
            "ID": 45,
            "Matrícula": 105,
            "Nombre": 190,
            "Grupo": 75,
            "Botellas": 75,
            "Fecha": 145
        }

        for columna in columnas:
            self.tree_entregas.heading(columna, text=columna)
            self.tree_entregas.column(
                columna,
                width=anchos[columna],
                anchor="center"
            )

        self.tree_entregas.pack(
            fill="both", expand=True, padx=10, pady=10
        )

        botones = tk.Frame(panel, bg=BLANCO)
        botones.pack(fill="x", padx=10, pady=(0, 10))

        self.crear_boton(
            botones,
            "Eliminar entrega seleccionada",
            self.eliminar_entrega,
            ROJO,
            27
        ).pack(side="left")

        self.crear_boton(
            botones,
            "Actualizar historial",
            self.cargar_tabla_entregas,
            TURQUESA,
            19
        ).pack(side="right")

    def cargar_tabla_entregas(self):
        """Carga todas las entregas ordenadas de la más reciente."""
        if not hasattr(self, "tree_entregas"):
            return

        for item in self.tree_entregas.get_children():
            self.tree_entregas.delete(item)

        with self.conectar() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT e.id, a.matricula, a.nombre, a.grupo,
                       e.botellas, e.fecha
                FROM entregas e
                INNER JOIN alumnos a ON e.matricula = a.matricula
                ORDER BY e.id DESC
            """)
            filas = cursor.fetchall()

        for fila in filas:
            self.tree_entregas.insert("", tk.END, values=fila)

    def cargar_historial_alumno(self, matricula):
        """Muestra en la barra de estado la matrícula consultada."""
        self.root.title(
            f"{NOMBRE_PROYECTO} | Historial de {matricula}"
        )

    # ========================================================
    # REPORTE Y FILTRO POR GRUPO
    # ========================================================

    def crear_panel_reporte(self):
        panel = tk.Frame(
            self.panel_der,
            bg=BLANCO,
            highlightbackground="#C7DDD0",
            highlightthickness=1
        )
        panel.pack(fill="both", expand=True)
        self.crear_titulo_seccion(panel, "▥  REPORTE POR GRUPO")

        controles = tk.Frame(panel, bg=BLANCO)
        controles.pack(fill="x", padx=10, pady=8)

        tk.Label(
            controles,
            text="Selecciona grupo:",
            bg=BLANCO,
            fg=GRAFITO,
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 8))

        self.combo_grupo = ttk.Combobox(
            controles,
            state="readonly",
            width=17
        )
        self.combo_grupo.pack(side="left", padx=4)
        self.combo_grupo.bind(
            "<<ComboboxSelected>>",
            lambda evento: self.cargar_tabla_reporte()
        )

        self.crear_boton(
            controles, "Generar", self.cargar_tabla_reporte,
            VERDE, 11
        ).pack(side="left", padx=5)

        self.crear_boton(
            controles, "Exportar CSV", self.exportar_reporte_csv,
            TURQUESA, 14
        ).pack(side="left", padx=5)

        self.crear_boton(
            controles, "Abrir Excel", self.abrir_excel,
            VERDE_OSCURO, 13
        ).pack(side="right", padx=5)

        columnas = (
            "Matrícula", "Nombre", "Grupo",
            "Total", "Pendientes", "Avance", "Estado"
        )
        self.tree_reporte = ttk.Treeview(
            panel,
            columns=columnas,
            show="headings",
            height=7
        )

        anchos = {
            "Matrícula": 95,
            "Nombre": 160,
            "Grupo": 65,
            "Total": 65,
            "Pendientes": 85,
            "Avance": 75,
            "Estado": 90
        }

        for columna in columnas:
            self.tree_reporte.heading(columna, text=columna)
            self.tree_reporte.column(
                columna,
                width=anchos[columna],
                anchor="center"
            )

        self.tree_reporte.tag_configure(
            "cumplido", background="#DDF3E5"
        )
        self.tree_reporte.tag_configure(
            "pendiente", background="#FFF4DF"
        )
        self.tree_reporte.pack(
            fill="both", expand=True, padx=10, pady=(0, 10)
        )

    def cargar_grupos_combobox(self):
        """Obtiene los grupos registrados para el filtro."""
        if not hasattr(self, "combo_grupo"):
            return

        grupo_anterior = self.combo_grupo.get()

        with self.conectar() as conn:
            cursor = conn.cursor()
            cursor.execute(
                "SELECT DISTINCT grupo FROM alumnos ORDER BY grupo"
            )
            grupos = [fila[0] for fila in cursor.fetchall()]

        self.combo_grupo["values"] = grupos

        if grupo_anterior in grupos:
            self.combo_grupo.set(grupo_anterior)
        elif grupos:
            self.combo_grupo.current(0)
        else:
            self.combo_grupo.set("")

    def consultar_reporte(self, grupo=""):
        """Devuelve los totales de alumnos para un grupo o todos."""
        with self.conectar() as conn:
            cursor = conn.cursor()

            consulta = """
                SELECT a.matricula, a.nombre, a.grupo,
                       COALESCE(SUM(e.botellas), 0) AS total
                FROM alumnos a
                LEFT JOIN entregas e ON a.matricula = e.matricula
            """

            parametros = ()
            if grupo:
                consulta += " WHERE a.grupo = ?"
                parametros = (grupo,)

            consulta += """
                GROUP BY a.matricula, a.nombre, a.grupo
                ORDER BY a.grupo, a.nombre
            """
            cursor.execute(consulta, parametros)
            return cursor.fetchall()

    def cargar_tabla_reporte(self):
        """Actualiza la tabla de avance individual."""
        if not hasattr(self, "tree_reporte"):
            return

        for item in self.tree_reporte.get_children():
            self.tree_reporte.delete(item)

        grupo = self.combo_grupo.get().strip()
        for fila in self.consultar_reporte(grupo):
            matricula, nombre, grupo_alumno, total = fila
            pendientes = max(META_BOTELLAS - total, 0)
            avance = min((total / META_BOTELLAS) * 100, 100)
            estado = "Cumplido" if total >= META_BOTELLAS else "Pendiente"
            etiqueta = "cumplido" if estado == "Cumplido" else "pendiente"

            self.tree_reporte.insert(
                "",
                tk.END,
                values=(
                    matricula,
                    nombre,
                    grupo_alumno,
                    total,
                    pendientes,
                    f"{avance:.1f}%",
                    estado
                ),
                tags=(etiqueta,)
            )

    # ========================================================
    # EXPORTACIÓN CSV
    # ========================================================

    def exportar_reporte_csv(self):
        """Permite guardar el reporte del grupo seleccionado como CSV."""
        grupo = self.combo_grupo.get().strip()

        if not grupo:
            messagebox.showwarning(
                "Selecciona un grupo",
                "No hay un grupo seleccionado para exportar."
            )
            return

        ruta = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("Archivo CSV", "*.csv")],
            initialfile=f"reporte_{grupo.replace(' ', '_')}.csv"
        )

        if not ruta:
            return

        resultados = self.consultar_reporte(grupo)

        try:
            with open(
                ruta,
                mode="w",
                newline="",
                encoding="utf-8-sig"
            ) as archivo:
                escritor = csv.writer(archivo)
                escritor.writerow([
                    "Matrícula", "Nombre", "Grupo",
                    "Total botellas", "Pendientes",
                    "Avance", "Estado"
                ])

                for matricula, nombre, grupo_alumno, total in resultados:
                    pendientes = max(META_BOTELLAS - total, 0)
                    avance = min((total / META_BOTELLAS) * 100, 100)
                    estado = "Cumplido" if total >= META_BOTELLAS else "Pendiente"

                    escritor.writerow([
                        matricula,
                        nombre,
                        grupo_alumno,
                        total,
                        pendientes,
                        f"{avance:.1f}%",
                        estado
                    ])

            messagebox.showinfo(
                "Exportación terminada",
                f"El reporte se guardó correctamente:\n{ruta}"
            )
        except OSError as error:
            messagebox.showerror(
                "No se pudo exportar",
                f"Revisa los permisos del archivo.\n\n{error}"
            )

    # ========================================================
    # ARCHIVO EXCEL AUTOMÁTICO
    # ========================================================

    def sincronizar_excel(self):
        """Crea o reconstruye el libro Excel con los datos actuales."""
        if not EXCEL_DISPONIBLE:
            return False

        try:
            libro = Workbook()
            hoja_historial = libro.active
            hoja_historial.title = "Historial"
            hoja_resumen = libro.create_sheet("Resumen")
            hoja_estadisticas = libro.create_sheet("Estadisticas")

            self.preparar_hoja(
                hoja_historial,
                [
                    "ID", "Matrícula", "Nombre",
                    "Grupo", "Botellas", "Fecha"
                ]
            )
            self.preparar_hoja(
                hoja_resumen,
                [
                    "Matrícula", "Nombre", "Grupo",
                    "Total botellas", "Pendientes",
                    "Avance", "Estado"
                ]
            )
            self.preparar_hoja(
                hoja_estadisticas,
                ["Indicador", "Resultado"]
            )

            self.llenar_excel_historial(hoja_historial)
            self.llenar_excel_resumen(hoja_resumen)
            self.llenar_excel_estadisticas(hoja_estadisticas)

            for hoja in libro.worksheets:
                self.ajustar_columnas(hoja)

            libro.save(self.ruta_excel)
            return True

        except PermissionError:
            messagebox.showwarning(
                "Excel está abierto",
                "Cierra RECYTECH_Registro.xlsx en Excel y vuelve a registrar."
            )
            return False
        except Exception as error:
            messagebox.showerror(
                "Error de Excel",
                f"No se pudo actualizar el archivo Excel:\n{error}"
            )
            return False

    def preparar_hoja(self, hoja, encabezados):
        """Aplica formato de encabezado y congela la primera fila."""
        hoja.append(encabezados)
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions

        relleno = PatternFill(
            fill_type="solid",
            fgColor="123B32"
        )
        fuente = Font(
            name="Calibri",
            size=11,
            bold=True,
            color="FFFFFF"
        )

        for celda in hoja[1]:
            celda.fill = relleno
            celda.font = fuente
            celda.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        hoja.row_dimensions[1].height = 25

    def llenar_excel_historial(self, hoja):
        """Agrega al Excel todas las entregas registradas."""
        with self.conectar() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT e.id, a.matricula, a.nombre,
                       a.grupo, e.botellas, e.fecha
                FROM entregas e
                INNER JOIN alumnos a ON e.matricula = a.matricula
                ORDER BY e.id DESC
            """)
            filas = cursor.fetchall()

        for fila in filas:
            hoja.append(list(fila))

        for fila in hoja.iter_rows(min_row=2):
            for celda in fila:
                celda.alignment = Alignment(
                    vertical="center",
                    horizontal="center"
                )

    def llenar_excel_resumen(self, hoja):
        """Agrega el total acumulado de cada alumno."""
        for fila in self.consultar_reporte():
            matricula, nombre, grupo, total = fila
            pendientes = max(META_BOTELLAS - total, 0)
            avance = min((total / META_BOTELLAS) * 100, 100)
            estado = "Cumplido" if total >= META_BOTELLAS else "Pendiente"

            hoja.append([
                matricula,
                nombre,
                grupo,
                total,
                pendientes,
                f"{avance:.1f}%",
                estado
            ])

        for fila in hoja.iter_rows(min_row=2):
            for celda in fila:
                celda.alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

    def llenar_excel_estadisticas(self, hoja):
        """Agrega indicadores generales al libro Excel."""
        alumnos, botellas, cumplidos = self.obtener_estadisticas()
        porcentaje = min((botellas / (alumnos * META_BOTELLAS)) * 100, 100) if alumnos else 0

        indicadores = [
            ("Fecha de actualización", datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
            ("Alumnos registrados", alumnos),
            ("Botellas recolectadas", botellas),
            ("Metas cumplidas", cumplidos),
            ("Meta por alumno", META_BOTELLAS),
            ("Avance global", f"{porcentaje:.1f}%")
        ]

        for indicador in indicadores:
            hoja.append(list(indicador))

        for fila in hoja.iter_rows(min_row=2):
            for celda in fila:
                celda.alignment = Alignment(
                    horizontal="left",
                    vertical="center"
                )

    def ajustar_columnas(self, hoja):
        """Calcula anchos de columna para facilitar la lectura."""
        for columna in hoja.columns:
            letra = get_column_letter(columna[0].column)
            ancho = 12

            for celda in columna:
                if celda.value is not None:
                    ancho = max(ancho, len(str(celda.value)) + 3)

            hoja.column_dimensions[letra].width = min(ancho, 34)

    def abrir_excel(self):
        """Abre el libro generado usando la aplicación predeterminada."""
        if not self.ruta_excel.exists():
            messagebox.showinfo(
                "Archivo no encontrado",
                "El archivo Excel todavía no existe."
            )
            return

        try:
            import os
            import sys
            import subprocess

            if sys.platform.startswith("win"):
                os.startfile(self.ruta_excel)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(self.ruta_excel)])
            else:
                subprocess.Popen(["xdg-open", str(self.ruta_excel)])
        except Exception as error:
            messagebox.showerror(
                "No se pudo abrir",
                f"El archivo está guardado en:\n{self.ruta_excel.resolve()}\n\n{error}"
            )

    # ========================================================
    # ACTUALIZACIÓN GENERAL
    # ========================================================

    def actualizar_todo(self):
        """Refresca tablas, indicadores y datos visibles."""
        self.cargar_tabla_entregas()
        self.cargar_tabla_reporte()
        self.actualizar_estadisticas()

    def cerrar_aplicacion(self):
        """Cierra el programa de manera ordenada."""
        respuesta = messagebox.askyesno(
            "Salir de RECYTECH",
            "¿Deseas cerrar el sistema?"
        )
        if respuesta:
            self.root.destroy()


# ============================================================
# INICIO DEL PROGRAMA
# ============================================================

def iniciar_aplicacion():
    """Prepara la ventana principal y ejecuta el ciclo de Tkinter."""
    ventana = tk.Tk()
    aplicacion = RecyTechApp(ventana)
    ventana.protocol("WM_DELETE_WINDOW", aplicacion.cerrar_aplicacion)
    ventana.mainloop()


if __name__ == "__main__":
    iniciar_aplicacion()
