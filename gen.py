import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image, ImageTk
import math

class ImageToWordApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Generador de Documentos Word con Imágenes")
        self.root.geometry("1000x850")
        
        # Variables
        self.imagenes_seleccionadas = []
        self.imagenes_por_pagina = tk.IntVar(value=9)
        self.ancho_imagen = tk.DoubleVar(value=5.0)
        self.alto_imagen = tk.DoubleVar(value=6.0)
        self.espacio_vertical = tk.DoubleVar(value=1.5)
        self.espacio_horizontal = tk.DoubleVar(value=1.5)
        self.orientacion = tk.StringVar(value="vertical")
        self.margen_pagina = tk.DoubleVar(value=1.5)
        
        # Vista previa
        self.preview_images = []
        self.pagina_actual = tk.IntVar(value=1)
        self.total_paginas = tk.IntVar(value=1)
        
        self.crear_interfaz()
    
    def crear_interfaz(self):
        # Panel Izquierdo - Controles y Configuración
        frame_izquierdo = tk.Frame(self.root, width=550)
        frame_izquierdo.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        
        # Selección de Imágenes
        frame_superior = tk.LabelFrame(frame_izquierdo, text="Imágenes", padx=10, pady=10)
        frame_superior.pack(fill="x", padx=5, pady=5)
        
        btn_seleccionar = tk.Button(frame_superior, text="Seleccionar Imágenes", 
                                    command=self.seleccionar_imagenes, bg="#4CAF50", fg="white", font=("Arial", 10))
        btn_seleccionar.pack(fill="x", pady=5)
        
        self.lbl_imagenes = tk.Label(frame_superior, text="0 imágenes seleccionadas", fg="gray", anchor="w")
        self.lbl_imagenes.pack(fill="x")
        
        # Lista de imágenes con scrollbar
        frame_lista = tk.Frame(frame_superior)
        frame_lista.pack(fill="both", expand=True, pady=5)
        
        scrollbar = tk.Scrollbar(frame_lista)
        scrollbar.pack(side="right", fill="y")
        
        self.lista_imagenes = tk.Listbox(frame_lista, height=6, selectmode=tk.MULTIPLE, yscrollcommand=scrollbar.set)
        self.lista_imagenes.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.lista_imagenes.yview)
        
        frame_botones = tk.Frame(frame_superior)
        frame_botones.pack(fill="x")
        
        btn_eliminar = tk.Button(frame_botones, text="Eliminar", command=self.eliminar_imagenes, bg="#f44336", fg="white")
        btn_eliminar.pack(side="left", padx=2)
        btn_subir = tk.Button(frame_botones, text="⬆️ Subir", command=self.mover_arriba, bg="#FF9800", fg="white")
        btn_subir.pack(side="left", padx=2)
        btn_bajar = tk.Button(frame_botones, text="⬇️ Bajar", command=self.mover_abajo, bg="#FF9800", fg="white")
        btn_bajar.pack(side="left", padx=2)
        
        # === Configuración de Página ===
        frame_config = tk.LabelFrame(frame_izquierdo, text="⚙️Configuración de Página", padx=10, pady=10)
        frame_config.pack(fill="x", padx=5, pady=5)
        
        # Fila 1
        tk.Label(frame_config, text="Imágenes por página:", font=("Arial", 9)).grid(row=0, column=0, sticky="w", pady=3)
        spin_imagenes = tk.Spinbox(frame_config, from_=1, to=25, textvariable=self.imagenes_por_pagina, width=5, command=self.actualizar_todo)
        spin_imagenes.grid(row=0, column=1, padx=5, pady=3)
        
        tk.Label(frame_config, text="Orientación:", font=("Arial", 9)).grid(row=0, column=2, sticky="w", pady=3)
        combo_orientacion = tk.OptionMenu(frame_config, self.orientacion, "vertical", "horizontal", command=lambda x: self.actualizar_todo())
        combo_orientacion.grid(row=0, column=3, padx=5, pady=3)
        
        # Fila 2: Tamaño de Imagen
        tk.Label(frame_config, text="Tamaño de Imagen", font=("Arial", 9, "bold"), fg="#1976D2").grid(row=1, column=0, columnspan=4, sticky="w", pady=(10,5))
        
        tk.Label(frame_config, text="Ancho (cm):").grid(row=2, column=0, sticky="w", pady=3)
        entry_ancho = tk.Entry(frame_config, textvariable=self.ancho_imagen, width=10)
        entry_ancho.grid(row=2, column=1, padx=5, pady=3)
        entry_ancho.bind('<KeyRelease>', lambda e: self.actualizar_todo())
        
        tk.Label(frame_config, text="Alto (cm):").grid(row=2, column=2, sticky="w", pady=3)
        entry_alto = tk.Entry(frame_config, textvariable=self.alto_imagen, width=10)
        entry_alto.grid(row=2, column=3, padx=5, pady=3)
        entry_alto.bind('<KeyRelease>', lambda e: self.actualizar_todo())
        
        # Fila 3: Espacios entre Imágenes
        tk.Label(frame_config, text="Espacios entre Imágenes", font=("Arial", 9, "bold"), fg="#1976D2").grid(row=3, column=0, columnspan=4, sticky="w", pady=(10,5))
        
        tk.Label(frame_config, text="Vertical (cm):").grid(row=4, column=0, sticky="w", pady=3)
        entry_espacio_v = tk.Entry(frame_config, textvariable=self.espacio_vertical, width=10)
        entry_espacio_v.grid(row=4, column=1, padx=5, pady=3)
        entry_espacio_v.bind('<KeyRelease>', lambda e: self.actualizar_todo())
        
        tk.Label(frame_config, text="Horizontal (cm):").grid(row=4, column=2, sticky="w", pady=3)
        entry_espacio_h = tk.Entry(frame_config, textvariable=self.espacio_horizontal, width=10)
        entry_espacio_h.grid(row=4, column=3, padx=5, pady=3)
        entry_espacio_h.bind('<KeyRelease>', lambda e: self.actualizar_todo())
        
        # Fila 4: Márgenes de Página
        tk.Label(frame_config, text="Márgenes de Página", font=("Arial", 9, "bold"), fg="#1976D2").grid(row=5, column=0, columnspan=4, sticky="w", pady=(10,5))
        
        tk.Label(frame_config, text="Margen (cm):").grid(row=6, column=0, sticky="w", pady=3)
        tk.Entry(frame_config, textvariable=self.margen_pagina, width=10).grid(row=6, column=1, padx=5, pady=3)
        
        # Info distribución
        self.lbl_distribucion = tk.Label(frame_config, text="Distribución: 3 columnas x 3 filas", fg="blue", anchor="w", font=("Arial", 9))
        self.lbl_distribucion.grid(row=7, column=0, columnspan=4, sticky="w", pady=10)
        
        # === Botones de Acción ===
        frame_inferior = tk.Frame(frame_izquierdo, padx=10, pady=10)
        frame_inferior.pack(fill="x", padx=5, pady=5)
        
        btn_generar = tk.Button(frame_inferior, text="📄 Generar Word", command=self.generar_word, bg="#2196F3", fg="white", font=("Arial", 12, "bold"))
        btn_generar.pack(fill="x", pady=5)
        
        btn_limpiar = tk.Button(frame_inferior, text="🗑️ Limpiar Todo", command=self.limpiar_todo, bg="#9E9E9E", fg="white")
        btn_limpiar.pack(fill="x")
        
        # Barra de progreso y Estado
        self.progress = ttk.Progressbar(frame_izquierdo, mode='determinate')
        self.progress.pack(fill="x", padx=10, pady=5)
        self.lbl_estado = tk.Label(frame_izquierdo, text="", fg="green", anchor="w", font=("Arial", 9))
        self.lbl_estado.pack(fill="x", padx=10)
        
        # Panel Derecho - Vista Previa con Paginación
        frame_derecho = tk.LabelFrame(self.root, text="👁️ Vista Previa", padx=10, pady=10, width=450)
        frame_derecho.pack(side="right", fill="both", padx=5, pady=5)
        
        # Controles de navegación de páginas
        frame_navegacion = tk.Frame(frame_derecho)
        frame_navegacion.pack(fill="x", pady=(0, 10))
        
        btn_prev = tk.Button(frame_navegacion, text="⬅️ Anterior", command=self.pagina_anterior, bg="#FF9800", fg="white")
        btn_prev.pack(side="left", padx=2)
        
        self.lbl_pagina = tk.Label(frame_navegacion, text="Página 1 de 1", font=("Arial", 11, "bold"), fg="#1976D2")
        self.lbl_pagina.pack(side="left", padx=10)
        
        btn_next = tk.Button(frame_navegacion, text="Siguiente ➡️", command=self.pagina_siguiente, bg="#FF9800", fg="white")
        btn_next.pack(side="left", padx=2)
        
        # Spinbox para ir a página específica
        tk.Label(frame_navegacion, text="Ir a:").pack(side="left", padx=(10, 2))
        self.spin_pagina = tk.Spinbox(frame_navegacion, from_=1, to=100, width=3, command=self.ir_a_pagina)
        self.spin_pagina.pack(side="left", padx=2)
        
        # Canvas para vista previa
        self.canvas_preview = tk.Canvas(frame_derecho, bg="#f0f0f0", highlightthickness=2, highlightbackground="#ccc")
        self.canvas_preview.pack(fill="both", expand=True)
        
        self.canvas_preview.bind('<Configure>', lambda e: self.actualizar_preview())
        
        # Trazas para actualizar automáticamente
        self.imagenes_por_pagina.trace('w', lambda *args: self.actualizar_todo())
        self.orientacion.trace('w', lambda *args: self.actualizar_todo())
        self.ancho_imagen.trace('w', lambda *args: self.actualizar_todo())
        self.alto_imagen.trace('w', lambda *args: self.actualizar_todo())
        self.espacio_vertical.trace('w', lambda *args: self.actualizar_todo())
        self.espacio_horizontal.trace('w', lambda *args: self.actualizar_todo())
        
        self.actualizar_distribucion()
        self.actualizar_todo()
    


    # GESTIÓN DE IMÁGENES
    
    def seleccionar_imagenes(self):
        archivos = filedialog.askopenfilenames(
            title="Seleccionar Imágenes",
            filetypes=[("Imágenes", "*.jpg *.jpeg *.png *.bmp *.tiff"), ("Todos", "*.*")]
        )
        for archivo in archivos:
            if archivo not in self.imagenes_seleccionadas:
                self.imagenes_seleccionadas.append(archivo)
                self.lista_imagenes.insert(tk.END, os.path.basename(archivo))
        self.lbl_imagenes.config(text=f"{len(self.imagenes_seleccionadas)} imágenes seleccionadas")
        self.actualizar_todo()
    
    def eliminar_imagenes(self):
        seleccion = self.lista_imagenes.curselection()
        for index in reversed(seleccion):
            self.imagenes_seleccionadas.pop(index)
            self.lista_imagenes.delete(index)
        self.lbl_imagenes.config(text=f"{len(self.imagenes_seleccionadas)} imágenes seleccionadas")
        self.actualizar_todo()
    
    def mover_arriba(self):
        seleccion = self.lista_imagenes.curselection()
        if seleccion:
            index = seleccion[0]
            if index > 0:
                self.imagenes_seleccionadas[index], self.imagenes_seleccionadas[index-1] = self.imagenes_seleccionadas[index-1], self.imagenes_seleccionadas[index]
                self.lista_imagenes.delete(index)
                self.lista_imagenes.delete(index-1)
                self.lista_imagenes.insert(index-1, os.path.basename(self.imagenes_seleccionadas[index-1]))
                self.lista_imagenes.insert(index, os.path.basename(self.imagenes_seleccionadas[index]))
                self.lista_imagenes.selection_set(index-1)
                self.actualizar_todo()
    
    def mover_abajo(self):
        seleccion = self.lista_imagenes.curselection()
        if seleccion:
            index = seleccion[0]
            if index < len(self.imagenes_seleccionadas) - 1:
                self.imagenes_seleccionadas[index], self.imagenes_seleccionadas[index+1] = self.imagenes_seleccionadas[index+1], self.imagenes_seleccionadas[index]
                self.lista_imagenes.delete(index)
                self.lista_imagenes.delete(index)
                self.lista_imagenes.insert(index, os.path.basename(self.imagenes_seleccionadas[index]))
                self.lista_imagenes.insert(index+1, os.path.basename(self.imagenes_seleccionadas[index+1]))
                self.lista_imagenes.selection_set(index+1)
                self.actualizar_todo()
    
    def limpiar_todo(self):
        self.imagenes_seleccionadas = []
        self.lista_imagenes.delete(0, tk.END)
        self.lbl_imagenes.config(text="0 imágenes seleccionadas")
        self.lbl_estado.config(text="")
        self.progress['value'] = 0
        self.preview_images = []
        self.pagina_actual.set(1)
        self.total_paginas.set(1)
        self.actualizar_todo()
    

    # NAVEGACIÓN DE PÁGINAS
    
    def calcular_total_paginas(self):
        """Calcula el total de páginas necesarias"""
        if not self.imagenes_seleccionadas:
            return 1
        imagenes_por_pagina = self.imagenes_por_pagina.get()
        return math.ceil(len(self.imagenes_seleccionadas) / imagenes_por_pagina)
    
    def actualizar_todo(self, *args):
        """Actualiza distribución, total de páginas y vista previa"""
        self.actualizar_distribucion()
        self.total_paginas.set(self.calcular_total_paginas())
        
        # Ajustar página actual si excede el total
        if self.pagina_actual.get() > self.total_paginas.get():
            self.pagina_actual.set(self.total_paginas.get())
        
        # Actualizar spinbox de página
        self.spin_pagina.config(to=max(1, self.total_paginas.get()))
        
        self.actualizar_preview()
    
    def pagina_anterior(self):
        """Ir a la página anterior"""
        if self.pagina_actual.get() > 1:
            self.pagina_actual.set(self.pagina_actual.get() - 1)
            self.actualizar_preview()
    
    def pagina_siguiente(self):
        """Ir a la página siguiente"""
        if self.pagina_actual.get() < self.total_paginas.get():
            self.pagina_actual.set(self.pagina_actual.get() + 1)
            self.actualizar_preview()
    
    def ir_a_pagina(self):
        """Ir a una página específica"""
        try:
            pagina = int(self.spin_pagina.get())
            if 1 <= pagina <= self.total_paginas.get():
                self.pagina_actual.set(pagina)
                self.actualizar_preview()
            else:
                self.spin_pagina.delete(0, tk.END)
                self.spin_pagina.insert(0, str(self.pagina_actual.get()))
        except:
            pass
    

    # VISTA PREVIA
    
    def actualizar_distribucion(self, *args):
        n = self.imagenes_por_pagina.get()
        columnas = math.ceil(math.sqrt(n))
        filas = math.ceil(n / columnas)
        self.lbl_distribucion.config(text=f"Distribución: {columnas} columnas x {filas} filas")
    
    def actualizar_preview(self, *args):
        """Dibuja la vista previa de la página seleccionada"""
        self.canvas_preview.delete("all")
        self.preview_images = []
        
        w = self.canvas_preview.winfo_width()
        h = self.canvas_preview.winfo_height()
        
        if w < 2 or h < 2:
            return
        
        # Actualizar etiqueta de página
        self.lbl_pagina.config(text=f"Página {self.pagina_actual.get()} de {self.total_paginas.get()}")
        
        # Dibujar "hoja" de papel
        margen_px = 30
        hoja_x0, hoja_y0 = margen_px, margen_px
        hoja_x1, hoja_y1 = w - margen_px, h - margen_px
        
        # Ajustar proporción según orientación
        orientacion = self.orientacion.get()
        if orientacion == "horizontal":
            if (hoja_x1 - hoja_x0) < (hoja_y1 - hoja_y0) * 1.4:
                hoja_y1 = hoja_y0 + (hoja_x1 - hoja_x0) / 1.4
        else:
            if (hoja_y1 - hoja_y0) < (hoja_x1 - hoja_x0) * 1.4:
                hoja_x1 = hoja_x0 + (hoja_y1 - hoja_y0) / 1.4
        
        self.canvas_preview.create_rectangle(hoja_x0, hoja_y0, hoja_x1, hoja_y1, fill="white", outline="#999", width=2)
        
        # Calcular grid
        n = self.imagenes_por_pagina.get()
        columnas = math.ceil(math.sqrt(n))
        filas = math.ceil(n / columnas)
        
        # Obtener espacios
        espacio_v = self.espacio_vertical.get()
        espacio_h = self.espacio_horizontal.get()
        
        espacio_v_px = min(espacio_v * 3, 15)
        espacio_h_px = min(espacio_h * 3, 15)
        
        area_ancho = hoja_x1 - hoja_x0 - (columnas - 1) * espacio_h_px
        area_alto = hoja_y1 - hoja_y0 - (filas - 1) * espacio_v_px
        
        celda_ancho = area_ancho / columnas
        celda_alto = area_alto / filas
        
        # Calcular imágenes de esta página
        pagina = self.pagina_actual.get()
        imagenes_por_pagina = self.imagenes_por_pagina.get()
        indice_inicio = (pagina - 1) * imagenes_por_pagina
        indice_fin = min(pagina * imagenes_por_pagina, len(self.imagenes_seleccionadas))
        
        # Dibujar imágenes de esta página
        total = len(self.imagenes_seleccionadas)
        for i in range(imagenes_por_pagina):
            indice_global = indice_inicio + i
            
            fila = i // columnas
            col = i % columnas
            
            x0 = hoja_x0 + col * (celda_ancho + espacio_h_px)
            y0 = hoja_y0 + fila * (celda_alto + espacio_v_px)
            x1 = x0 + celda_ancho
            y1 = y0 + celda_alto
            
            # Color según si hay imagen
            if indice_global < total:
                color = "#4CAF50"
            else:
                color = "#e0e0e0"
            
            self.canvas_preview.create_rectangle(x0, y0, x1, y1, fill=color, outline="#666", width=1)
            
            centro_x = (x0 + x1) / 2
            centro_y = (y0 + y1) / 2
            
            if indice_global < total:
                nombre = os.path.basename(self.imagenes_seleccionadas[indice_global])
                if len(nombre) > 15:
                    nombre = nombre[:12] + "..."
                
                # Número de imagen global
                self.canvas_preview.create_text(centro_x, centro_y - 10, text=f"#{indice_global + 1}", font=("Arial", 10, "bold"), fill="white")
                self.canvas_preview.create_text(centro_x, centro_y + 10, text=nombre, font=("Arial", 8), fill="white")
                
                # Miniatura
                try:
                    img = Image.open(self.imagenes_seleccionadas[indice_global])
                    img.thumbnail((int(celda_ancho)-10, int(celda_alto)-20))
                    photo = ImageTk.PhotoImage(img)
                    self.preview_images.append(photo)
                    self.canvas_preview.create_image(centro_x, centro_y, image=photo)
                except:
                    pass
            else:
                self.canvas_preview.create_text(centro_x, centro_y, text=f"{i+1}", font=("Arial", 10), fill="#999")
        
        # Información de la página
        info_text = f"Página {pagina} de {self.total_paginas.get()} | Imágenes: {indice_inicio+1}-{indice_fin} de {total}"
        self.canvas_preview.create_text(w/2, h - 15, text=info_text, font=("Arial", 8), fill="#666", anchor="s")
        
        # Botones deshabilitados si no hay páginas
        if self.total_paginas.get() <= 1:
            pass  # Podrías deshabilitar botones aquí si quieres
    

    # GENERAR WORD
    
    def calcular_filas_columnas(self, imagenes_por_pagina):
        columnas = math.ceil(math.sqrt(imagenes_por_pagina))
        filas = math.ceil(imagenes_por_pagina / columnas)
        return filas, columnas
    
    def generar_word(self):
        if not self.imagenes_seleccionadas:
            messagebox.showwarning("Advertencia", "Selecciona al menos una imagen")
            return
        
        try:
            doc = Document()
            margen = Cm(self.margen_pagina.get())
            for section in doc.sections:
                section.top_margin = margen
                section.bottom_margin = margen
                section.left_margin = margen
                section.right_margin = margen
                if self.orientacion.get() == "horizontal":
                    section.orientation = WD_ORIENT.LANDSCAPE
            
            imagenes_por_pagina = self.imagenes_por_pagina.get()
            ancho_cm = self.ancho_imagen.get()
            alto_cm = self.alto_imagen.get()
            espacio_v = self.espacio_vertical.get()
            espacio_h = self.espacio_horizontal.get()
            
            filas, columnas = self.calcular_filas_columnas(imagenes_por_pagina)
            total_imagenes = len(self.imagenes_seleccionadas)
            indice_actual = 0
            pagina_actual = 0
            
            self.progress['maximum'] = total_imagenes
            
            while indice_actual < total_imagenes:
                pagina_actual += 1
                for fila in range(filas):
                    if indice_actual >= total_imagenes:
                        break
                    parrafo = doc.add_paragraph()
                    parrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    imagenes_en_fila = 0
                    for columna in range(columnas):
                        if indice_actual < total_imagenes and imagenes_en_fila < columnas:
                            ruta_imagen = self.imagenes_seleccionadas[indice_actual]
                            imagen_temp = self.redimensionar_imagen(ruta_imagen, ancho_cm, alto_cm)
                            run = parrafo.add_run()
                            run.add_picture(imagen_temp, width=Cm(ancho_cm), height=Cm(alto_cm))
                            if columna < columnas - 1 and indice_actual < total_imagenes - 1:
                                if (indice_actual + 1) % columnas != 0:
                                    parrafo.add_run(" " * int(espacio_h * 2))
                            indice_actual += 1
                            imagenes_en_fila += 1
                            self.progress['value'] = indice_actual
                            self.root.update()
                            try:
                                os.remove(imagen_temp)
                            except:
                                pass
                    if fila < filas - 1 and indice_actual < total_imagenes:
                        if (indice_actual) % columnas == 0:
                            for _ in range(int(espacio_v * 3)):
                                parrafo_salto = doc.add_paragraph()
                                parrafo_salto.paragraph_format.space_after = Pt(0)
                                parrafo_salto.paragraph_format.space_before = Pt(0)
                                parrafo_salto.paragraph_format.line_spacing = Pt(6)
                if indice_actual < total_imagenes:
                    doc.add_page_break()
            
            ruta_guardado = filedialog.asksaveasfilename(
                defaultextension=".docx",
                filetypes=[("Documentos Word", "*.docx")],
                initialfile="documento_imagenes.docx"
            )
            
            if ruta_guardado:
                doc.save(ruta_guardado)
                self.lbl_estado.config(text=f"Documento guardado: {os.path.basename(ruta_guardado)}")
                messagebox.showinfo("Éxito", f"Documento generado con {total_imagenes} imágenes\nen {pagina_actual} página(s)\n\n Las imágenes son EDITABLES y MOVIBLES en Word")
        
        except Exception as e:
            messagebox.showerror("❌Error", f"Error al generar el documento:\n{str(e)}")
            self.lbl_estado.config(text=f"❌ Error: {str(e)}")
    
    def redimensionar_imagen(self, ruta_imagen, ancho_cm, alto_cm):
        img = Image.open(ruta_imagen)
        ancho_px = int(ancho_cm * 37.8)
        alto_px = int(alto_cm * 37.8)
        img_resized = img.resize((ancho_px, alto_px), Image.Resampling.LANCZOS)
        ruta_temp = f"temp_{os.path.basename(ruta_imagen)}"
        img_resized.save(ruta_temp)
        return ruta_temp

# ============================================
# EJECUTAR APLICACIÓN
# ============================================

if __name__ == "__main__":
    root = tk.Tk()
    app = ImageToWordApp(root)
    root.mainloop()