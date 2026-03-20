# Generador de Documentos


Es una aplicación de escritorio para generar documentos de Word profesionales con imágenes incrustadas. Permite organizar múltiples imágenes en un layout personalizado con vista previa en tiempo real.

## 🚀 Características

- **Interfaz gráfica intuitiva** con vista previa en tiempo real
- **Gestión de imágenes múltiples**: selección, reordenamiento y eliminación
- **Configuración flexible de página**:
  - Número de imágenes por página (1-25)
  - Orientación: vertical u horizontal
  - Dimensiones personalizables (ancho y alto en cm)
  - Espaciado vertical y horizontal
  - Márgenes de página
- **Vista previa paginada** con navegación
- **Generación de documentos Word** editables
- **Distribución automática en grid** para layouts óptimos

![alt text](image.png)

## 📋 Requisitos

- **Python 3.8 o superior**
- **Dependencias**: Ver [requirements.txt](requirements.txt)

## 🛠️ Instalación

1. **Clona el repositorio**:
   ```bash
   git clone https://github.com/tu-usuario/generador-documentos.git
   cd generador-documentos
   ```

2. **Crea un entorno virtual** (opcional pero recomendado):
   ```bash
   python -m venv venv
   # En Windows:
   venv\Scripts\activate
   # En Linux/Mac:
   source venv/bin/activate
   ```

3. **Instala las dependencias**:
   ```bash
   pip install -r requirements.txt
   ```

## 📖 Uso

### Ejecutar la aplicación

```bash
python gen.py
```

### Flujo de trabajo típico

1. **Seleccionar imágenes**: Haz clic en "Seleccionar Imágenes" y elige múltiples archivos de imagen (JPG, PNG, BMP, TIFF, GIF)

2. **Configurar el layout**:
   - Ajusta el número de imágenes por página
   - Selecciona la orientación (vertical/horizontal)
   - Configura las dimensiones de las imágenes
   - Ajusta el espaciado y márgenes

3. **Vista previa**: Usa el panel derecho para ver cómo quedará el documento. Navega entre páginas con los botones Anterior/Siguiente.

4. **Generar documento**: Haz clic en "📄 Generar Word" y guarda el archivo .docx

5. **Editar en Word**: El documento generado es completamente editable - puedes mover, redimensionar o eliminar imágenes según necesites.

## 🔨 Compilación (Crear ejecutable)

Para crear un ejecutable independiente usando PyInstaller:

```bash
# Instalar PyInstaller si no está instalado
pip install pyinstaller==6.19.0

# Compilar usando el archivo de configuración
pyinstaller GeneradorDocumentos.spec

# El ejecutable se creará en:
# dist/GeneradorDocumentos.exe
```
```