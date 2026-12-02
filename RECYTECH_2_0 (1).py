import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import csv
import shutil
import os
import sys
import subprocess
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    EXCEL_DISPONIBLE = True
except ImportError:
    EXCEL_DISPONIBLE = False

NOMBRE_PROYECTO = "RECYTECH"
DB_NAME = "recytech.db"
EXCEL_NAME = "RECYTECH_Registro.xlsx"
META_BOTELLAS = 120

# Paleta más viva
FONDO = "#F1F8F4"
BLANCO = "#FFFFFF"
VERDE_OSCURO = "#123B32"
VERDE = "#16834A"
VERDE_BRILLANTE = "#20A464"
MENTA = "#DDF5E7"
TURQUESA = "#13A6A0"
AZUL = "#2878A8"
AMARILLO = "#F2B544"
ROJO = "#D94B4B"
TEXTO = "#20332B"
GRIS = "#6C7D74"
BORDE = "#D5E7DC"


class RecyTechApp:
    def __init__(self, root):
        self.root = root
        self.root.title("RECYTECH 2.0 | Gestión de reciclaje escolar")
        self.root.geometry("1450x900")
        self.root.minsize(1120, 720)
        self.root.configure(bg=FONDO)
        self.carpeta_proyecto = Path(__file__).resolve().parent
        self.ruta_db = self.carpeta_proyecto / DB_NAME
        self.ruta_excel = self.carpeta_proyecto / EXCEL_NAME
        self.matricula_actual = None

        self.configurar_estilos()
        self.crear_bd()
        self.crear_interfaz()
        self.cargar_grupos_combobox()
        self.actualizar_todo()
        self.actualizar_reloj()

        if EXCEL_DISPONIBLE:
            self.sincronizar_excel()

    # ---------------- BASE DE DATOS ----------------
    def conectar(self):
        conn = sqlite3.connect(self.ruta_db)
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def crear_bd(self):
        with self.conectar() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS alumnos (
                    matricula TEXT PRIMARY KEY,
                    nombre TEXT NOT NULL,
                    grupo TEXT NOT NULL
                )
            """)
            # Migración compatible con la base de datos anterior.
            columnas = [fila[1] for fila in conn.execute("PRAGMA table_info(alumnos)")]
            if "activo" not in columnas:
                conn.execute("ALTER TABLE alumnos ADD COLUMN activo INTEGER NOT NULL DEFAULT 1")
            conn.execute("""
                CREATE TABLE IF NOT EXISTS entregas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    matricula TEXT NOT NULL,
                    botellas INTEGER NOT NULL CHECK(botellas > 0),
                    fecha TEXT NOT NULL,
                    FOREIGN KEY (matricula) REFERENCES alumnos(matricula)
                )
            """)
            conn.execute("""
                CREATE INDEX IF NOT EXISTS idx_entregas_matricula
                ON entregas(matricula)
            """)

    def obtener_estadisticas(self):
        with self.conectar() as conn:
            activos = conn.execute("SELECT COUNT(*) FROM alumnos WHERE activo=1").fetchone()[0]
            inactivos = conn.execute("SELECT COUNT(*) FROM alumnos WHERE activo=0").fetchone()[0]
            botellas = conn.execute("SELECT COALESCE(SUM(botellas),0) FROM entregas").fetchone()[0]
            metas = conn.execute("""
                SELECT COUNT(*) FROM (
                    SELECT a.matricula
                    FROM alumnos a LEFT JOIN entregas e ON a.matricula=e.matricula
                    WHERE a.activo=1
                    GROUP BY a.matricula
                    HAVING COALESCE(SUM(e.botellas),0) >= ?
                )
            """, (META_BOTELLAS,)).fetchone()[0]
        return activos, inactivos, int(botellas), metas

    def consultar_total(self, matricula):
        with self.conectar() as conn:
            fila = conn.execute(
                "SELECT COALESCE(SUM(botellas),0) FROM entregas WHERE matricula=?",
                (matricula,)
            ).fetchone()
        return int(fila[0])

    def consultar_reporte(self, grupo="", incluir_inactivos=False):
        consulta = """
            SELECT a.matricula, a.nombre, a.grupo, a.activo,
                   COALESCE(SUM(e.botellas),0) AS total
            FROM alumnos a
            LEFT JOIN entregas e ON a.matricula=e.matricula
        """
        condiciones, parametros = [], []
        if grupo:
            condiciones.append("a.grupo=?")
            parametros.append(grupo)
        if not incluir_inactivos:
            condiciones.append("a.activo=1")
        if condiciones:
            consulta += " WHERE " + " AND ".join(condiciones)
        consulta += """
            GROUP BY a.matricula,a.nombre,a.grupo,a.activo
            ORDER BY a.activo DESC,a.grupo,a.nombre
        """
        with self.conectar() as conn:
            return conn.execute(consulta, parametros).fetchall()

    # ---------------- ESTILOS Y COMPONENTES ----------------
    def configurar_estilos(self):
        estilo = ttk.Style()
        estilo.theme_use("clam")
        estilo.configure("Treeview", background=BLANCO, foreground=TEXTO,
                         fieldbackground=BLANCO, rowheight=30,
                         font=("Segoe UI", 9))
        estilo.configure("Treeview.Heading", background=VERDE_OSCURO,
                         foreground=BLANCO, font=("Segoe UI", 9, "bold"), padding=8)
        estilo.map("Treeview", background=[("selected", TURQUESA)],
                   foreground=[("selected", BLANCO)])
        estilo.configure("TCombobox", padding=6)
        estilo.configure("TNotebook", background=FONDO, borderwidth=0)
        estilo.configure("TNotebook.Tab", padding=(15, 9), font=("Segoe UI", 9, "bold"))

    def boton(self, padre, texto, comando, color=VERDE, ancho=None):
        b = tk.Button(padre, text=texto, command=comando, bg=color, fg=BLANCO,
                      activebackground=VERDE_OSCURO, activeforeground=BLANCO,
                      relief="flat", bd=0, cursor="hand2",
                      font=("Segoe UI", 9, "bold"), padx=12, pady=8)
        if ancho:
            b.configure(width=ancho)
        return b

    def entrada(self, padre, ancho=25):
        return tk.Entry(padre, width=ancho, font=("Segoe UI", 10),
                        relief="solid", bd=1, highlightthickness=1,
                        highlightbackground=BORDE, highlightcolor=TURQUESA)

    def titulo(self, padre, texto):
        barra = tk.Frame(padre, bg=VERDE_OSCURO)
        barra.pack(fill="x")
        tk.Label(barra, text=texto, bg=VERDE_OSCURO, fg=BLANCO,
                 font=("Segoe UI", 10, "bold"), padx=13, pady=10).pack(anchor="w")

    def tarjeta(self, padre, titulo, valor, color):
        marco = tk.Frame(padre, bg=BLANCO, highlightbackground=BORDE, highlightthickness=1)
        marco.pack(side="left", fill="both", expand=True, padx=5)
        tk.Frame(marco, bg=color, height=5).pack(fill="x")
        tk.Label(marco, text=titulo, bg=BLANCO, fg=GRIS,
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=13, pady=(10, 2))
        lbl = tk.Label(marco, text=valor, bg=BLANCO, fg=TEXTO,
                       font=("Segoe UI", 21, "bold"))
        lbl.pack(anchor="w", padx=13, pady=(0, 10))
        return lbl

    # ---------------- INTERFAZ ----------------
    def crear_interfaz(self):
        header = tk.Frame(self.root, bg=VERDE_OSCURO, height=112)
        header.pack(fill="x")
        header.pack_propagate(False)

        marca = tk.Frame(header, bg=VERDE_OSCURO)
        marca.pack(side="left", padx=24, pady=17)
        tk.Label(marca, text="♻  RECYTECH", bg=VERDE_OSCURO, fg=BLANCO,
                 font=("Segoe UI", 27, "bold")).pack(anchor="w")
        tk.Label(marca, text="RECICLA  •  REGISTRA  •  CUIDA EL PLANETA",
                 bg=VERDE_OSCURO, fg="#A9E7C5",
                 font=("Segoe UI", 9, "bold")).pack(anchor="w")

        derecha = tk.Frame(header, bg=VERDE_OSCURO)
        derecha.pack(side="right", padx=24, pady=19)
        tk.Label(derecha, text=f"META INDIVIDUAL  |  {META_BOTELLAS} BOTELLAS PET",
                 bg="#1C5748", fg=BLANCO, padx=15, pady=8,
                 font=("Segoe UI", 10, "bold")).pack(anchor="e")
        self.lbl_reloj = tk.Label(derecha, text="", bg=VERDE_OSCURO,
                                  fg="#C9EBDD", font=("Segoe UI", 10))
        self.lbl_reloj.pack(anchor="e", pady=(7, 0))

        contenido = tk.Frame(self.root, bg=FONDO)
        contenido.pack(fill="both", expand=True, padx=16, pady=14)

        tarjetas = tk.Frame(contenido, bg=FONDO)
        tarjetas.pack(fill="x", pady=(0, 12))
        self.lbl_activos = self.tarjeta(tarjetas, "ESTUDIANTES ACTIVOS", "0", VERDE)
        self.lbl_botellas = self.tarjeta(tarjetas, "BOTELLAS RECOLECTADAS", "0", TURQUESA)
        self.lbl_metas = self.tarjeta(tarjetas, "METAS CUMPLIDAS", "0", AZUL)
        self.lbl_inactivos = self.tarjeta(tarjetas, "BAJAS REGISTRADAS", "0", AMARILLO)

        self.tabs = ttk.Notebook(contenido)
        self.tabs.pack(fill="both", expand=True)
        self.tab_inicio = tk.Frame(self.tabs, bg=FONDO)
        self.tab_alumnos = tk.Frame(self.tabs, bg=FONDO)
        self.tab_entregas = tk.Frame(self.tabs, bg=FONDO)
        self.tab_reportes = tk.Frame(self.tabs, bg=FONDO)
        self.tabs.add(self.tab_inicio, text="  Inicio  ")
        self.tabs.add(self.tab_alumnos, text="  Estudiantes  ")
        self.tabs.add(self.tab_entregas, text="  Entregas e historial  ")
        self.tabs.add(self.tab_reportes, text="  Reportes y herramientas  ")

        self.crear_tab_inicio()
        self.crear_tab_alumnos()
        self.crear_tab_entregas()
        self.crear_tab_reportes()

        pie = tk.Frame(self.root, bg=VERDE_OSCURO, height=28)
        pie.pack(fill="x", side="bottom")
        pie.pack_propagate(False)
        tk.Label(pie, text="RECYTECH 2.0  |  Pequeñas acciones, grandes cambios",
                 bg=VERDE_OSCURO, fg="#C9EBDD",
                 font=("Segoe UI", 8)).pack(pady=5)

    def crear_tab_inicio(self):
        bienvenida = tk.Frame(self.tab_inicio, bg=BLANCO,
                              highlightbackground=BORDE, highlightthickness=1)
        bienvenida.pack(fill="x", padx=8, pady=8)
        tk.Label(bienvenida, text="¡Bienvenido al centro de control RECYTECH!",
                 bg=BLANCO, fg=VERDE_OSCURO,
                 font=("Segoe UI", 19, "bold")).pack(anchor="w", padx=20, pady=(18, 4))
        tk.Label(bienvenida,
                 text="Administra estudiantes, registra entregas de PET y consulta el impacto del reciclaje escolar.",
                 bg=BLANCO, fg=GRIS, font=("Segoe UI", 10)).pack(anchor="w", padx=20, pady=(0, 18))

        acciones = tk.Frame(self.tab_inicio, bg=FONDO)
        acciones.pack(fill="x", padx=4, pady=8)
        for texto, detalle, tab, color in [
            ("＋ Registrar estudiante", "Agregar una persona al sistema", self.tab_alumnos, VERDE),
            ("♻ Registrar entrega", "Guardar una nueva entrega de botellas", self.tab_entregas, TURQUESA),
            ("▤ Consultar reportes", "Revisar avances y exportaciones", self.tab_reportes, AZUL)
        ]:
            tarjeta = tk.Frame(acciones, bg=BLANCO, highlightbackground=BORDE, highlightthickness=1)
            tarjeta.pack(side="left", fill="both", expand=True, padx=5)
            tk.Frame(tarjeta, bg=color, height=5).pack(fill="x")
            tk.Label(tarjeta, text=texto, bg=BLANCO, fg=TEXTO,
                     font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=15, pady=(13, 4))
            tk.Label(tarjeta, text=detalle, bg=BLANCO, fg=GRIS,
                     font=("Segoe UI", 9)).pack(anchor="w", padx=15, pady=(0, 12))
            self.boton(tarjeta, "Abrir sección", lambda t=tab: self.tabs.select(t), color).pack(
                anchor="w", padx=15, pady=(0, 14))

        resumen = tk.Frame(self.tab_inicio, bg=BLANCO,
                           highlightbackground=BORDE, highlightthickness=1)
        resumen.pack(fill="both", expand=True, padx=8, pady=8)
        self.titulo(resumen, "  ACTIVIDAD RECIENTE")
        self.tree_reciente = ttk.Treeview(
            resumen, columns=("Fecha", "Estudiante", "Grupo", "Botellas"),
            show="headings", height=8
        )
        for col, width in [("Fecha", 190), ("Estudiante", 300), ("Grupo", 120), ("Botellas", 120)]:
            self.tree_reciente.heading(col, text=col)
            self.tree_reciente.column(col, width=width, anchor="center")
        self.tree_reciente.pack(fill="both", expand=True, padx=12, pady=12)

    def crear_tab_alumnos(self):
        formulario = tk.Frame(self.tab_alumnos, bg=BLANCO,
                              highlightbackground=BORDE, highlightthickness=1)
        formulario.pack(fill="x", padx=8, pady=8)
        self.titulo(formulario, "  REGISTRO Y EDICIÓN DE ESTUDIANTES")
        cuerpo = tk.Frame(formulario, bg=BLANCO)
        cuerpo.pack(fill="x", padx=14, pady=12)

        self.entry_matricula = self.entrada(cuerpo, 20)
        self.entry_nombre = self.entrada(cuerpo, 28)
        self.entry_grupo = self.entrada(cuerpo, 15)
        for i, (texto, widget) in enumerate([
            ("Matrícula", self.entry_matricula),
            ("Nombre completo", self.entry_nombre),
            ("Grupo", self.entry_grupo)
        ]):
            tk.Label(cuerpo, text=texto, bg=BLANCO, fg=TEXTO,
                     font=("Segoe UI", 9, "bold")).grid(row=0, column=i, sticky="w", padx=5)
            widget.grid(row=1, column=i, padx=5, pady=5, sticky="w")

        botones = tk.Frame(cuerpo, bg=BLANCO)
        botones.grid(row=1, column=3, padx=8)
        self.boton(botones, "＋ Registrar", self.registrar_alumno, VERDE).pack(side="left", padx=3)
        self.boton(botones, "Guardar cambios", self.editar_alumno, AZUL).pack(side="left", padx=3)
        self.boton(botones, "Limpiar", self.limpiar_formulario_alumno, GRIS).pack(side="left", padx=3)

        barra = tk.Frame(self.tab_alumnos, bg=FONDO)
        barra.pack(fill="x", padx=8, pady=(2, 6))
        tk.Label(barra, text="Mostrar:", bg=FONDO, fg=TEXTO,
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        self.filtro_alumnos = ttk.Combobox(barra, state="readonly", width=18,
                                           values=("Activos", "Dados de baja", "Todos"))
        self.filtro_alumnos.current(0)
        self.filtro_alumnos.pack(side="left", padx=7)
        self.filtro_alumnos.bind("<<ComboboxSelected>>", lambda e: self.cargar_alumnos())

        tabla = tk.Frame(self.tab_alumnos, bg=BLANCO,
                         highlightbackground=BORDE, highlightthickness=1)
        tabla.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.titulo(tabla, "  DIRECTORIO DE ESTUDIANTES")
        columnas = ("Matrícula", "Nombre", "Grupo", "Total PET", "Estado")
        self.tree_alumnos = ttk.Treeview(tabla, columns=columnas, show="headings", height=12)
        for col, width in zip(columnas, (150, 300, 120, 120, 130)):
            self.tree_alumnos.heading(col, text=col)
            self.tree_alumnos.column(col, width=width, anchor="center")
        self.tree_alumnos.tag_configure("inactivo", foreground="#9A6A27", background="#FFF6E4")
        self.tree_alumnos.pack(fill="both", expand=True, padx=12, pady=10)
        self.tree_alumnos.bind("<<TreeviewSelect>>", self.seleccionar_alumno)

        acciones = tk.Frame(tabla, bg=BLANCO)
        acciones.pack(fill="x", padx=12, pady=(0, 12))
        self.boton(acciones, "Dar de baja", self.dar_de_baja, ROJO).pack(side="left", padx=3)
        self.boton(acciones, "Reactivar estudiante", self.reactivar_alumno, VERDE).pack(side="left", padx=3)
        self.boton(acciones, "Actualizar lista", self.cargar_alumnos, TURQUESA).pack(side="right", padx=3)

    def crear_tab_entregas(self):
        buscar = tk.Frame(self.tab_entregas, bg=BLANCO,
                          highlightbackground=BORDE, highlightthickness=1)
        buscar.pack(fill="x", padx=8, pady=8)
        self.titulo(buscar, "  REGISTRAR ENTREGA DE BOTELLAS PET")
        fila = tk.Frame(buscar, bg=BLANCO)
        fila.pack(fill="x", padx=14, pady=12)
        tk.Label(fila, text="Matrícula:", bg=BLANCO, fg=TEXTO,
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        self.entry_buscar = self.entrada(fila, 20)
        self.entry_buscar.pack(side="left", padx=8)
        self.boton(fila, "Buscar estudiante", self.buscar_alumno, TURQUESA).pack(side="left", padx=4)
        self.lbl_info_alumno = tk.Label(fila, text="Ningún estudiante seleccionado",
                                        bg=MENTA, fg=TEXTO, padx=12, pady=8,
                                        font=("Segoe UI", 9, "bold"))
        self.lbl_info_alumno.pack(side="left", padx=12, fill="x", expand=True)

        fila2 = tk.Frame(buscar, bg=BLANCO)
        fila2.pack(fill="x", padx=14, pady=(0, 12))
        tk.Label(fila2, text="Cantidad de botellas:", bg=BLANCO, fg=TEXTO,
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        self.entry_botellas = self.entrada(fila2, 12)
        self.entry_botellas.pack(side="left", padx=8)
        self.boton(fila2, "♻ Guardar entrega", self.registrar_entrega, VERDE_BRILLANTE).pack(side="left")
        self.lbl_avance = tk.Label(fila2, text=f"Meta individual: {META_BOTELLAS} botellas",
                                   bg=BLANCO, fg=VERDE, font=("Segoe UI", 9, "bold"))
        self.lbl_avance.pack(side="left", padx=18)

        tabla = tk.Frame(self.tab_entregas, bg=BLANCO,
                         highlightbackground=BORDE, highlightthickness=1)
        tabla.pack(fill="both", expand=True, padx=8, pady=8)
        self.titulo(tabla, "  HISTORIAL GENERAL DE ENTREGAS")
        cols = ("ID", "Matrícula", "Nombre", "Grupo", "Botellas", "Fecha y hora")
        self.tree_entregas = ttk.Treeview(tabla, columns=cols, show="headings", height=13)
        for col, width in zip(cols, (55, 130, 250, 100, 100, 190)):
            self.tree_entregas.heading(col, text=col)
            self.tree_entregas.column(col, width=width, anchor="center")
        self.tree_entregas.pack(fill="both", expand=True, padx=12, pady=10)
        acciones = tk.Frame(tabla, bg=BLANCO)
        acciones.pack(fill="x", padx=12, pady=(0, 12))
        self.boton(acciones, "Eliminar entrega seleccionada", self.eliminar_entrega, ROJO).pack(side="left")
        self.boton(acciones, "Actualizar historial", self.cargar_tabla_entregas, TURQUESA).pack(side="right")

    def crear_tab_reportes(self):
        controles = tk.Frame(self.tab_reportes, bg=BLANCO,
                             highlightbackground=BORDE, highlightthickness=1)
        controles.pack(fill="x", padx=8, pady=8)
        self.titulo(controles, "  REPORTES, EXPORTACIÓN Y RESPALDO")
        fila = tk.Frame(controles, bg=BLANCO)
        fila.pack(fill="x", padx=14, pady=13)
        tk.Label(fila, text="Grupo:", bg=BLANCO, fg=TEXTO,
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        self.combo_grupo = ttk.Combobox(fila, state="readonly", width=18)
        self.combo_grupo.pack(side="left", padx=8)
        self.boton(fila, "Generar reporte", self.cargar_tabla_reporte, VERDE).pack(side="left", padx=4)
        self.boton(fila, "Exportar grupo a CSV", self.exportar_reporte_csv, TURQUESA).pack(side="left", padx=4)
        self.boton(fila, "Actualizar Excel", self.boton_sincronizar_excel, AZUL).pack(side="left", padx=4)
        self.boton(fila, "Abrir Excel", self.abrir_excel, VERDE_OSCURO).pack(side="left", padx=4)
        self.boton(fila, "Crear respaldo DB", self.crear_respaldo, AMARILLO).pack(side="left", padx=4)

        tabla = tk.Frame(self.tab_reportes, bg=BLANCO,
                         highlightbackground=BORDE, highlightthickness=1)
        tabla.pack(fill="both", expand=True, padx=8, pady=8)
        self.titulo(tabla, "  RESUMEN DE AVANCE POR ESTUDIANTE")
        cols = ("Matrícula", "Nombre", "Grupo", "Total", "Pendientes", "Avance", "Estado")
        self.tree_reporte = ttk.Treeview(tabla, columns=cols, show="headings", height=14)
        for col, width in zip(cols, (130, 250, 100, 90, 110, 100, 120)):
            self.tree_reporte.heading(col, text=col)
            self.tree_reporte.column(col, width=width, anchor="center")
        self.tree_reporte.tag_configure("cumplido", background="#DDF3E5")
        self.tree_reporte.tag_configure("pendiente", background="#FFF4DF")
        self.tree_reporte.pack(fill="both", expand=True, padx=12, pady=12)

    # ---------------- RELOJ Y ACTUALIZACIÓN ----------------
    def actualizar_reloj(self):
        ahora = datetime.now()
        dias = [
            "lunes", "martes", "miércoles", "jueves",
            "viernes", "sábado", "domingo"
        ]
        fecha_espanol = (
            f"{dias[ahora.weekday()].capitalize()}, "
            f"{ahora.strftime('%d/%m/%Y')}   |   "
            f"{ahora.strftime('%H:%M:%S')}"
        )
        self.lbl_reloj.config(text=fecha_espanol)
        self.root.after(1000, self.actualizar_reloj)

    def actualizar_todo(self):
        self.actualizar_estadisticas()
        self.cargar_alumnos()
        self.cargar_tabla_entregas()
        self.cargar_tabla_reporte()
        self.cargar_actividad_reciente()
        self.cargar_grupos_combobox()

    def actualizar_estadisticas(self):
        activos, inactivos, botellas, metas = self.obtener_estadisticas()
        self.lbl_activos.config(text=str(activos))
        self.lbl_inactivos.config(text=str(inactivos))
        self.lbl_botellas.config(text=f"{botellas:,}")
        self.lbl_metas.config(text=str(metas))

    def cargar_actividad_reciente(self):
        if not hasattr(self, "tree_reciente"):
            return
        for item in self.tree_reciente.get_children():
            self.tree_reciente.delete(item)
        with self.conectar() as conn:
            filas = conn.execute("""
                SELECT e.fecha,a.nombre,a.grupo,e.botellas
                FROM entregas e JOIN alumnos a ON a.matricula=e.matricula
                ORDER BY e.id DESC LIMIT 10
            """).fetchall()
        for fila in filas:
            self.tree_reciente.insert("", tk.END, values=fila)

    # ---------------- ESTUDIANTES ----------------
    def limpiar_formulario_alumno(self):
        self.entry_matricula.config(state="normal")
        self.entry_matricula.delete(0, tk.END)
        self.entry_nombre.delete(0, tk.END)
        self.entry_grupo.delete(0, tk.END)
        self.entry_matricula.focus_set()

    def registrar_alumno(self):
        matricula = self.entry_matricula.get().strip()
        nombre = self.entry_nombre.get().strip()
        grupo = self.entry_grupo.get().strip()
        if not all((matricula, nombre, grupo)):
            messagebox.showwarning("Datos incompletos", "Completa matrícula, nombre y grupo.")
            return
        try:
            with self.conectar() as conn:
                conn.execute("INSERT INTO alumnos(matricula,nombre,grupo,activo) VALUES(?,?,?,1)",
                             (matricula, nombre, grupo))
        except sqlite3.IntegrityError:
            messagebox.showerror("Matrícula existente", "Esa matrícula ya está registrada. Si corresponde a una baja, puedes reactivarla.")
            return
        self.limpiar_formulario_alumno()
        self.actualizar_todo()
        self.sincronizar_excel()
        messagebox.showinfo("Registro correcto", f"{nombre} se agregó al sistema.")

    def seleccionar_alumno(self, _evento=None):
        seleccion = self.tree_alumnos.selection()
        if not seleccion:
            return
        valores = self.tree_alumnos.item(seleccion[0], "values")
        self.limpiar_formulario_alumno()
        self.entry_matricula.insert(0, valores[0])
        self.entry_nombre.insert(0, valores[1])
        self.entry_grupo.insert(0, valores[2])
        self.entry_matricula.config(state="readonly")

    def editar_alumno(self):
        matricula = self.entry_matricula.get().strip()
        nombre = self.entry_nombre.get().strip()
        grupo = self.entry_grupo.get().strip()
        if not matricula or not nombre or not grupo:
            messagebox.showwarning("Datos incompletos", "Selecciona un estudiante y completa nombre y grupo.")
            return
        with self.conectar() as conn:
            cursor = conn.execute("UPDATE alumnos SET nombre=?,grupo=? WHERE matricula=?",
                                  (nombre, grupo, matricula))
        if cursor.rowcount == 0:
            messagebox.showerror("No encontrado", "No se encontró ese estudiante.")
            return
        self.actualizar_todo()
        self.sincronizar_excel()
        messagebox.showinfo("Actualizado", "Los datos del estudiante fueron modificados.")

    def alumno_seleccionado(self):
        seleccion = self.tree_alumnos.selection()
        if not seleccion:
            messagebox.showwarning("Selecciona un estudiante", "Primero selecciona una fila de la lista.")
            return None
        return self.tree_alumnos.item(seleccion[0], "values")[0]

    def dar_de_baja(self):
        matricula = self.alumno_seleccionado()
        if not matricula:
            return
        with self.conectar() as conn:
            fila = conn.execute("SELECT nombre,activo FROM alumnos WHERE matricula=?", (matricula,)).fetchone()
        if not fila or fila[1] == 0:
            messagebox.showinfo("Información", "Ese estudiante ya está dado de baja.")
            return
        if not messagebox.askyesno("Confirmar baja",
                                   f"¿Dar de baja a {fila[0]}?\n\nSus entregas e historial se conservarán."):
            return
        with self.conectar() as conn:
            conn.execute("UPDATE alumnos SET activo=0 WHERE matricula=?", (matricula,))
        self.actualizar_todo()
        self.sincronizar_excel()
        messagebox.showinfo("Baja registrada", "El estudiante fue dado de baja. Su historial se conservó.")

    def reactivar_alumno(self):
        matricula = self.alumno_seleccionado()
        if not matricula:
            return
        with self.conectar() as conn:
            fila = conn.execute("SELECT nombre,activo FROM alumnos WHERE matricula=?", (matricula,)).fetchone()
        if not fila or fila[1] == 1:
            messagebox.showinfo("Información", "Selecciona un estudiante que esté dado de baja.")
            return
        if not messagebox.askyesno("Confirmar reactivación", f"¿Reactivar a {fila[0]}?"):
            return
        with self.conectar() as conn:
            conn.execute("UPDATE alumnos SET activo=1 WHERE matricula=?", (matricula,))
        self.actualizar_todo()
        self.sincronizar_excel()
        messagebox.showinfo("Reactivado", "El estudiante vuelve a estar activo.")

    def cargar_alumnos(self):
        if not hasattr(self, "tree_alumnos"):
            return
        for item in self.tree_alumnos.get_children():
            self.tree_alumnos.delete(item)
        filtro = self.filtro_alumnos.get()
        condicion = "" if filtro == "Todos" else ("=1" if filtro == "Activos" else "=0")
        consulta = """
            SELECT a.matricula,a.nombre,a.grupo,a.activo,
                   COALESCE(SUM(e.botellas),0)
            FROM alumnos a LEFT JOIN entregas e ON a.matricula=e.matricula
        """
        if condicion:
            consulta += " WHERE a.activo" + condicion
        consulta += " GROUP BY a.matricula ORDER BY a.activo DESC,a.nombre"
        with self.conectar() as conn:
            filas = conn.execute(consulta).fetchall()
        for matricula, nombre, grupo, activo, total in filas:
            estado = "Activo" if activo else "Dado de baja"
            self.tree_alumnos.insert("", tk.END,
                values=(matricula, nombre, grupo, total, estado),
                tags=() if activo else ("inactivo",))

    # ---------------- ENTREGAS E HISTORIAL ----------------
    def buscar_alumno(self):
        matricula = self.entry_buscar.get().strip()
        if not matricula:
            messagebox.showwarning("Dato necesario", "Escribe una matrícula.")
            return
        with self.conectar() as conn:
            alumno = conn.execute(
                "SELECT nombre,grupo,activo FROM alumnos WHERE matricula=?", (matricula,)
            ).fetchone()
        if not alumno:
            self.matricula_actual = None
            self.lbl_info_alumno.config(text="No se encontró esa matrícula.", bg="#FCEAEA", fg=ROJO)
            self.lbl_avance.config(text=f"Meta individual: {META_BOTELLAS} botellas")
            return
        if not alumno[2]:
            self.matricula_actual = None
            self.lbl_info_alumno.config(text=f"{alumno[0]} está dado de baja. Reactívalo para registrar entregas.",
                                        bg="#FFF1D6", fg="#8A5A13")
            return
        self.matricula_actual = matricula
        total = self.consultar_total(matricula)
        pendiente = max(META_BOTELLAS-total, 0)
        avance = min(total/META_BOTELLAS*100, 100)
        self.lbl_info_alumno.config(text=f"{alumno[0]}  |  Grupo: {alumno[1]}  |  Matrícula: {matricula}",
                                    bg=MENTA, fg=TEXTO)
        self.lbl_avance.config(text=f"Entregadas: {total}  |  Pendientes: {pendiente}  |  Avance: {avance:.1f}%")

    def registrar_entrega(self):
        matricula = self.entry_buscar.get().strip()
        cantidad_txt = self.entry_botellas.get().strip()
        if not matricula or not cantidad_txt.isdigit() or int(cantidad_txt) <= 0:
            messagebox.showwarning("Cantidad incorrecta", "Busca un estudiante activo e indica un entero mayor que cero.")
            return
        with self.conectar() as conn:
            alumno = conn.execute("SELECT nombre,activo FROM alumnos WHERE matricula=?", (matricula,)).fetchone()
            if not alumno:
                messagebox.showerror("No encontrado", "Primero busca un estudiante registrado.")
                return
            if not alumno[1]:
                messagebox.showerror("Estudiante inactivo", "Reactiva al estudiante antes de registrar entregas.")
                return
            conn.execute("INSERT INTO entregas(matricula,botellas,fecha) VALUES(?,?,?)",
                         (matricula, int(cantidad_txt), datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        self.entry_botellas.delete(0, tk.END)
        self.buscar_alumno()
        self.actualizar_todo()
        self.sincronizar_excel()
        messagebox.showinfo("Entrega registrada", f"Se registraron {cantidad_txt} botellas para {alumno[0]}.")

    def cargar_tabla_entregas(self):
        if not hasattr(self, "tree_entregas"):
            return
        for item in self.tree_entregas.get_children():
            self.tree_entregas.delete(item)
        with self.conectar() as conn:
            filas = conn.execute("""
                SELECT e.id,a.matricula,a.nombre,a.grupo,e.botellas,e.fecha
                FROM entregas e JOIN alumnos a ON a.matricula=e.matricula
                ORDER BY e.id DESC
            """).fetchall()
        for fila in filas:
            self.tree_entregas.insert("", tk.END, values=fila)

    def eliminar_entrega(self):
        seleccion = self.tree_entregas.selection()
        if not seleccion:
            messagebox.showwarning("Selecciona una entrega", "Selecciona una fila del historial.")
            return
        valores = self.tree_entregas.item(seleccion[0], "values")
        if not messagebox.askyesno("Confirmar", f"¿Eliminar la entrega ID {valores[0]}?"):
            return
        with self.conectar() as conn:
            conn.execute("DELETE FROM entregas WHERE id=?", (valores[0],))
        self.actualizar_todo()
        self.sincronizar_excel()
        messagebox.showinfo("Eliminada", "La entrega fue eliminada y los reportes se actualizaron.")

    # ---------------- REPORTES Y EXPORTACIÓN ----------------
    def cargar_grupos_combobox(self):
        if not hasattr(self, "combo_grupo"):
            return
        anterior = self.combo_grupo.get()
        with self.conectar() as conn:
            grupos = [r[0] for r in conn.execute("SELECT DISTINCT grupo FROM alumnos ORDER BY grupo")]
        self.combo_grupo["values"] = grupos
        if anterior in grupos:
            self.combo_grupo.set(anterior)
        elif grupos:
            self.combo_grupo.current(0)
        else:
            self.combo_grupo.set("")

    def cargar_tabla_reporte(self):
        if not hasattr(self, "tree_reporte"):
            return
        for item in self.tree_reporte.get_children():
            self.tree_reporte.delete(item)
        grupo = self.combo_grupo.get().strip()
        for matricula, nombre, grupo_alumno, activo, total in self.consultar_reporte(grupo):
            pendientes = max(META_BOTELLAS-total, 0)
            avance = min(total/META_BOTELLAS*100, 100)
            estado = "Cumplido" if total >= META_BOTELLAS else "Pendiente"
            if not activo:
                estado = "Inactivo"
            tag = "cumplido" if total >= META_BOTELLAS and activo else "pendiente"
            self.tree_reporte.insert("", tk.END,
                values=(matricula,nombre,grupo_alumno,total,pendientes,f"{avance:.1f}%",estado),
                tags=(tag,))

    def exportar_reporte_csv(self):
        grupo = self.combo_grupo.get().strip()
        if not grupo:
            messagebox.showwarning("Selecciona grupo", "No hay un grupo disponible para exportar.")
            return
        ruta = filedialog.asksaveasfilename(
            defaultextension=".csv", filetypes=[("Archivo CSV","*.csv")],
            initialfile=f"reporte_{grupo.replace(' ','_')}.csv")
        if not ruta:
            return
        try:
            with open(ruta, "w", newline="", encoding="utf-8-sig") as archivo:
                escritor = csv.writer(archivo)
                escritor.writerow(["Matrícula","Nombre","Grupo","Total botellas","Pendientes","Avance","Estado"])
                for matricula,nombre,grupo_alumno,activo,total in self.consultar_reporte(grupo, True):
                    pendiente = max(META_BOTELLAS-total,0)
                    avance = min(total/META_BOTELLAS*100,100)
                    estado = ("Cumplido" if total >= META_BOTELLAS else "Pendiente") if activo else "Dado de baja"
                    escritor.writerow([matricula,nombre,grupo_alumno,total,pendiente,f"{avance:.1f}%",estado])
            messagebox.showinfo("Exportación correcta", f"Reporte guardado en:\n{ruta}")
        except OSError as error:
            messagebox.showerror("Error al exportar", str(error))

    # ---------------- EXCEL ----------------
    def sincronizar_excel(self, mostrar_mensaje=False):
        if not EXCEL_DISPONIBLE:
            if mostrar_mensaje:
                messagebox.showwarning("OpenPyXL no disponible", "Instala la dependencia con: pip install openpyxl")
            return False
        try:
            libro = Workbook()
            h = libro.active
            h.title = "Historial"
            r = libro.create_sheet("Resumen")
            e = libro.create_sheet("Estadisticas")
            self.formatear_hoja(h, ["ID","Matrícula","Nombre","Grupo","Botellas","Fecha"])
            self.formatear_hoja(r, ["Matrícula","Nombre","Grupo","Total","Pendientes","Avance","Estado"])
            self.formatear_hoja(e, ["Indicador","Resultado"])
            with self.conectar() as conn:
                filas = conn.execute("""
                    SELECT e.id,a.matricula,a.nombre,a.grupo,e.botellas,e.fecha
                    FROM entregas e JOIN alumnos a ON a.matricula=e.matricula ORDER BY e.id DESC
                """).fetchall()
            for fila in filas:
                h.append(list(fila))
            for matricula,nombre,grupo,activo,total in self.consultar_reporte("", True):
                pendiente = max(META_BOTELLAS-total,0)
                avance = min(total/META_BOTELLAS*100,100)
                estado = ("Cumplido" if total >= META_BOTELLAS else "Pendiente") if activo else "Dado de baja"
                r.append([matricula,nombre,grupo,total,pendiente,f"{avance:.1f}%",estado])
            activos,inactivos,botellas,metas = self.obtener_estadisticas()
            for fila in [
                ("Fecha de actualización",datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
                ("Estudiantes activos",activos),("Estudiantes dados de baja",inactivos),
                ("Botellas recolectadas",botellas),("Metas cumplidas",metas),
                ("Meta individual",META_BOTELLAS)
            ]:
                e.append(list(fila))
            for hoja in libro.worksheets:
                for columna in hoja.columns:
                    letra = get_column_letter(columna[0].column)
                    ancho = max(12, min(34, max(len(str(c.value or "")) for c in columna)+3))
                    hoja.column_dimensions[letra].width = ancho
            libro.save(self.ruta_excel)
            if mostrar_mensaje:
                messagebox.showinfo("Excel actualizado", f"Archivo guardado en:\n{self.ruta_excel}")
            return True
        except PermissionError:
            messagebox.showwarning("Excel abierto", "Cierra RECYTECH_Registro.xlsx y vuelve a intentarlo.")
            return False
        except Exception as error:
            messagebox.showerror("Error de Excel", str(error))
            return False

    def formatear_hoja(self, hoja, encabezados):
        hoja.append(encabezados)
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions
        relleno = PatternFill("solid", fgColor="123B32")
        fuente = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        for celda in hoja[1]:
            celda.fill = relleno
            celda.font = fuente
            celda.alignment = Alignment(horizontal="center", vertical="center")
        hoja.row_dimensions[1].height = 25

    def boton_sincronizar_excel(self):
        if not EXCEL_DISPONIBLE:
            messagebox.showwarning("Falta OpenPyXL", "Abre la terminal y ejecuta: pip install openpyxl")
            return
        self.sincronizar_excel(mostrar_mensaje=True)

    def abrir_excel(self):
        if not self.ruta_excel.exists():
            self.sincronizar_excel()
        if not self.ruta_excel.exists():
            messagebox.showwarning("No disponible", "No se pudo crear el archivo Excel.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.ruta_excel)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(self.ruta_excel)])
            else:
                subprocess.Popen(["xdg-open", str(self.ruta_excel)])
        except Exception as error:
            messagebox.showerror("No se pudo abrir", str(error))

    def crear_respaldo(self):
        destino = filedialog.asksaveasfilename(
            defaultextension=".db", filetypes=[("Base de datos SQLite","*.db")],
            initialfile=f"recytech_respaldo_{datetime.now():%Y%m%d_%H%M}.db")
        if not destino:
            return
        try:
            shutil.copy2(self.ruta_db, destino)
            messagebox.showinfo("Respaldo creado", f"Copia de seguridad guardada en:\n{destino}")
        except OSError as error:
            messagebox.showerror("Error de respaldo", str(error))


def iniciar_aplicacion():
    ventana = tk.Tk()
    app = RecyTechApp(ventana)
    ventana.mainloop()


if __name__ == "__main__":
    iniciar_aplicacion()
