import os
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image
import math

class ImgWord:
    def __init__(self, root):
        self.root=root
        self.root.title("Generador de word con Imagenes")
        self.root.geometry("650x500")


        #Variables para guadar medidas
        self.imagenes_seleccionadas= []
        self.imagenes_paginas= tk.IntVar()
        self.ancho_imagen=tk.DoubleVar()
        self.alto_imagen= tk.DoubleVar()
        self.espacio_vertical=tk.DoubleVar()
        self.espacio_horizontal=tk.DoubleVar()
        self.orientacion=tk.StringVar()
        self.margen_pagina=tk.DoubleVar(value=2.54)

        self.crear_interfaz()


    def crear_interfaz(self):
        #Seleccion de imagenes
        frame_superior= tk.LabelFrame(self.root, text="Imagenes", padx=10,pady=10)
        frame_superior.pack(fill="x", padx=10, pady=5)

        btnSeleccionar= tk.Button(frame_superior, text="Seleccionar Imagenes"
                                  ,command=self.seleccionar_imagenes,  bg="#050a2b",fg="white", font=("Arial", 10))
        btnSeleccionar.pack(fill="x", pady=5)

        self.lbl_imagenes= tk.Label(frame_superior, text="0 imagenes seleccionadas", fg="red", anchor="w")
        self.lbl_imagenes.pack(fill="x")

        frame_lista= tk.Frame(frame_superior)
        frame_lista.pack(fill="both", expand=True, pady=5)


        scrollbar= tk.Scrollbar(frame_lista)
        scrollbar.pack(side="right", fill="y")

        self.lista_imagenes= tk.Listbox(frame_lista, height=8, selectmode=tk.MULTIPLE, yscrollcommand=scrollbar.set)
        self.lista_imagenes.pack(fill="both", expand=True)
        scrollbar.config(command=self.lista_imagenes.yview)

#Seccion de botones para eliminar imagenes seleccionadas
        frame_botones=tk.Frame(frame_superior)
        frame_botones.pack(fill="x")

        btnEliminar= tk.Button(frame_botones, text="Eliminar Seleccion", 
                               command=self.eliminar_seleccion, bg="#a80000", fg="white", font=("Arial", 10))
        btnEliminar.pack(side="left", padx=2)

        #botnes de movimiento
        btnSubir=tk.Button(frame_botones, text="Subir", 
                           command=self.mover_arriba, bg="#007acc", fg="white", font=("Arial", 10))
        btnSubir.pack(side="left", padx=2)

        btnBajar=tk.Button(frame_botones, text="Bajar", command=self.mover_abajo, bg="#007acc", fg="white", font=("Arial", 10))
        btnBajar.pack(side="left", padx=2)


#FRAME DE CONFIGURACION DE LA PAGINA
        frame_configuracion=tk.LabelFrame(self.root, text=" Configuracion  de la pagina", pdx=10, pdy=5)
        frame_configuracion.pack(fill="x", padx=10, pady=5)

        #FIlas
        tk.Label(frame_configuracion, text="Imagenes por pagina:").grid(row=0, column=0, sticky="w", pady=3)
        tk.Spinbox(frame_configuracion, from_=1, to=25, textvariable=self.imagenes_paginas, width=5).grid(row=0, column=1, padx=5, pady=3)

        tk.Label(frame_configuracion, text=("orientacion:").grid(row=0, column=2, sticky="w", pady=3))
        combo_orientacion= tk.OptionMenu(frame_configuracion, self.orientacion, "vertical", "horizontal")
        combo_orientacion.grid(row=0, column=3, padx=5, pady=3)

        #Fila 2
        tk.Label(frame_configuracion, text="Ancho de imagen (cm)").grid(row=1, column=0, sticky="w",pady=3)
        tk.Entry(frame_configuracion, textvariable=self.ancho_imagen, width=10).grid(row=1, column=1, padx=5, pady=3)

        tk.Label(frame_configuracion, text="Alto de imagen (cm)").grid(row=1, column=2, sticky="w", pady=3)
        tk.Entry(frame_configuracion, textvariable=self.alto_imagen, width=10).grid(row=1, column=3, padx=5, pady=3)

        #Fila 3
        tk.Label(frame_configuracion, text="Espacio vertical (cm)").grid(row=2, column=0, sticky="w", pady=3)
        tk.Entry(frame_configuracion, textvariable=self.espacio_vertical, width=10).grid(row=2, column=1, padx=5, pady=3)

        tk.Label(frame_configuracion, text="Espacio horizontal (cm)").grid(row=2, column=2, sticky="w", pady=3)
        tk.Entry(frame_configuracion, textvariable=self.espacio_horizontal, width=10).grid(row=2, column=3, padx=5, pady=3)

        #Fila 4
        tk.Label(frame_configuracion, text="Margen de pagina (cm)").grid(row=3, column=0, sticky="w", pady=3)
        tk.Entry(frame_configuracion, textvariable=self.margen_pagina, width=10).grid(row=3, column=1, padx=5, pady=3)

        #info de distribucion
        self.lbl_distribucion=tk.Label(frame_configuracion, text="Distribucion: 3 filas x 3 columnas", fg="blue", anchor="w")
        self.lbl_distribucion.grid(row=4, column=0, columnspan=4, sticky="w", pady=5)

        frame_inferior = tk.Frame(self.root, padx=10, pady=10)
        frame_inferior.pack(fill="x", padx=10, pady=5)

        #Boton de generar
        btnGenerar=tk.Button(frame_inferior,text="Generar word", command=self.generar.word, bg="#2196F3", fg="white", font=("Arial", 12))
        btnGenerar.pack(fill="x", pady=5)

        #Boton limpiar
        btnLimpiar=tk.Button(frame_inferior, text="Limpiar", command=self.limpiar, bg="#f44336", fg="white", font=("Arial", 12))
        btnLimpiar.pack(fill="x", pady=5)

        #barra de progreso
        self.progress=tk.Progressbar(self.root,mode="determinate")
        self.progress.pack(fill="x", padx=10,pady=5)

        #Estado
        self.lbl_progreso=tk.Label(self.root, text="", fg="green", anchor="w", font=("Arial",9))
        self.lbl_progreso.pack(fill="x", padx=10, pady=5)

        #actualizar distribucion al cambiar imagenes por pagina
        self.imagenes_paginas.trace("w", self.actualizar_distribucion)

        def actualizar_distribucion(self, *args):
            n= self.imagenes_paginas.get()
            #calcula el numero de columnas necesario para acomodar n imagenes en una distribucion cuadrada
            columnas=math.ceil(math.sqrt(n))
            #calcula filas necesarias para acomodar n imagenes en el numero de columnas
            filas=math.ceil(n/columnas) 
            self.lbl_distribucion.config(text=f"Distribucion: {filas} filas X {columnas} columnas")


        def seleccionar_imagenes(self):
            archivos= filedialog.askopenfilenames(
                title="Seleccionar imagenes",
                filetypes=[("imagenes", "*.jpg *.jpeg *.png *.gif"), ("Todos", "*.*")]
            )

            if archivos:
                for archivo in archivos:
                    if archivo not in self.imagenes_seleccionadas:
                        self.imagenes_seleccionadas.append(archivo) #Agrega la imagen a la lista de seleccionadas
                        self.lista_imagenes.insert(tk.END, os.path.basename(archivo)) #Agrega el nombre del archivo a la lista visual

                self.lbl_imagenes.config(text=f"{len(self.imagenes_seleccionadas)} imagenes seleccionadas")


        def eliminar_imagenes(self):
            #Obtiene los indices de las imagenes seleccionadas en la lista visual
            seleccion=self.lista_imagenes.curselection()
            #recorre los indices en orden inverso para evitar problemas al eliminar elementos de la lista mientras se itera
            for index in reversed(seleccion):
                #Elimina la imagen de la lista de seleccionadas usando el indice
                self.imagenes_seleccionadas.pop(index)
                #Elimina el nombre del archivo de la lista visual usando el indice
                self.lista_imagenes.delete(index)

            self.lbl_imagenes.config(text=f"{len(self.imagenes_seleccionadas)} imagenes seleccionadas")
        
        def mover_arriba(self):
            seleccion=self.lista_imagenes.curselection()
            #Verifica que haya al menos un elemento seleccionado y que no sea el primero de la lista
            if seleccion:
                #Obtiene el indice del primer elemento seleccionado en la lista visual
                index=seleccion[0]
                if index > 0:
                    #intercambia la imagen en la lista de seleccionadas usando el indice y el indice anterior
                    self.imagenes_seleccionadas[index], self.imagenes_seleccionadas[index-1]= \
                    self.imagenes_seleccionadas[index-1], self.imagenes_seleccionadas[index]

                    #actualizar lista
                    #Elimina el nombre del archivo de la lista visual usando el indice
                    self.lista_imagenes.delete(index)
                    #Elimina el nombre del archivo de la lista visual usando el indice anterior
                    self.lista_imagenes.delete(index-1)
                    #Agrega el nombre del archivo en la nueva posicion usando el indice y el indice anterior
                    self.lista_imagenes.insert(index-1, os.path.basename(self.imagenes_seleccionadas[index-1]))
                    self.lista_imagenes.insert(index, os.path.basename(self.imagenes_seleccionadas[index]))
                    self.lista_imagenes.select_set(index-1)#Selecciona el nuevo indice del elemento movido hacia arriba en la lista visual

        def mover_abajo(self):
            seleccion= self.lista_imagenes.curselection()
            if seleccion:
                index=seleccion[0]
                #Verifica que el indice no sea el ultimo de la lista para evitar errores al intentar mover un elemento hacia abajo
                if index < len(self.imagenes_seleccionadas)-1:
                    #intercambia la imagen de las lista de seleccionadas usando el indice y el indice siguiente
                    self.imagenes_selccionadas[index], self.imagenes_seleccionadas[index+1]= \
                    self.imagenes_seleccionadas[index+1], self.imagenes_seleccionadas[index]

                    #Actualzar lista
                    self.lista_imagenes.delete(index) #Elimina el nombre del archivo de la lista visual usando el indice
                    self.lista_imagenes.delete(index) #Elimina el nombre del archivo de la lista visual usando el indice siguiente
                    self.lista_imagenes.insert(index, os.path.basename(self.imagenes_seleccionadas[index])) #Agrega el nombre del archivo en la nueva posicion usando el indice
                    self.lista_imagenes.insert(index+1, os.path.basename(self.imagenes_seleccionadas[index+1])) #Agrega el nombre del archivo en la nueva posicion usando el indice siguiente
                    self.lista_imagenes.select_set(index+1) #Selecciona el nuevo indice del elemento movido hacia abajo en la lista visual


        def limpiar_todo(self):
            self.imagenes_seleccionadas= []
            self.lista_imagenes.delete(0, tk.END)
            self.lbl_imagenes.config(text="0 imagenes seleccionadas")
            self.lbl_estado.config(text="")
            self.preress.config(value=0)


if __name__ == "__main__":
    root = tk.Tk()
    
    # Importar ttk aquí para evitar errores
    from tkinter import ttk
    
    app = ImgWord(root)
    root.mainloop()








