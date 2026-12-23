# Word Embedded Extractor

[English](README.md) | **Español**

Utilidad en Python para recuperar archivos adjuntos, objetos OLE e imágenes de documentos de Microsoft Word. Está pensada para trabajar con documentos que contienen archivos incrustados que Word no puede abrir o que resulta incómodo guardar individualmente.

La extracción se realiza en local. No requiere Microsoft Word, Adobe Acrobat ni Microsoft Visio y no modifica el documento de origen.

La interfaz, los mensajes del programa y los nombres de las carpetas de salida están actualmente en español.

## Compatibilidad

| Elemento | Tratamiento |
|---|---|
| Documentos de entrada | DOCX, DOCM, DOTX y DOTM no cifrados |
| Archivos adjuntos OLE (Ole10Native) | Recupera los bytes del archivo y el nombre almacenado cuando está disponible |
| PDF de Acrobat | Extrae el PDF del flujo CONTENTS o de un paquete compatible |
| Visio, Word, Excel y PowerPoint clásicos | Reconoce los contenedores OLE nativos y conserva el contenedor completo |
| VSDX, DOCX, XLSX, PPTX y variantes | Reconoce paquetes Office Open XML incrustados |
| Otros adjuntos | Recupera los formatos empaquetados, incluidos TXT, ZIP y otros archivos |
| Imágenes | Archivos de word/media, incluidas posibles vistas previas de objetos |
| Objetos no reconocidos | Conserva los objetos originales y los flujos OLE disponibles |
| Vínculos a archivos externos | Los identifica en el informe sin acceder a su destino |

No todos los objetos OLE contienen un archivo independiente. Un objeto vinculado, cifrado, dañado o de un formato no reconocido puede no ser recuperable.

## Requisitos

- Python 3.10 o posterior.
- Las dependencias indicadas en `requirements.txt`.
- Tkinter, incluido habitualmente con Python para Windows, si se quiere utilizar el selector gráfico. La línea de comandos no necesita Tkinter.

## Instalación

Clona o descarga este repositorio y abre una terminal en su directorio raíz.

### Windows (PowerShell)

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

No es necesario activar el entorno virtual ni cambiar la política de ejecución de PowerShell.

### Linux y macOS

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

## Uso

### Selector gráfico

Ejecuta el programa sin argumentos. Podrás seleccionar uno o varios documentos y elegir una carpeta de destino. Si no indicas un destino, se creará una carpeta junto a cada documento.

```powershell
.\.venv\Scripts\python.exe extractor.py
```

### Extraer un documento

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos\informe.docx"
```

### Extraer todos los documentos de una carpeta

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos" --recursive
```

La búsqueda por carpeta incluye las extensiones admitidas, excluye archivos temporales de Word y evita volver a recorrer carpetas de extracción anteriores.

### Especificar un directorio de salida

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos\informe.docx" -o "C:\Salida"
```

### Guardar todos los flujos de los objetos OLE

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos\informe.docx" --dump-streams
```

### Opciones disponibles

| Argumento | Descripción |
|---|---|
| `-o, --output` | Carpeta padre donde se guardan las extracciones |
| `-r, --recursive` | Busca documentos también en subdirectorios |
| `--no-media` | Omite imágenes y vistas previas |
| `--dump-streams` | Exporta todos los flujos OLE; de forma predeterminada se guardan si el objeto no se reconoce |
| `--max-mib N` | Tamaño máximo por parte o flujo. Valor predeterminado: 256 MiB; 0 desactiva el límite |
| `--version` | Muestra la versión |
| `-h, --help` | Muestra la ayuda |

Los ejemplos de Windows también se pueden ejecutar con `python3 extractor.py` en sistemas Unix, sustituyendo las rutas por las correspondientes. En un entorno virtual, utiliza su intérprete.

## Archivos de salida

Para un documento `informe.docx`, se crea una carpeta como esta:

```text
informe_EXTRAIDO/
├── Archivos_recuperados/
├── Objetos_originales/
├── Imagenes_y_previsualizaciones/
├── Flujos_OLE/
├── Informe_extraccion.json
└── Inventario_archivos.csv
```

Las carpetas de contenido se crean cuando contienen archivos.

- **Archivos_recuperados:** archivos identificados y extraídos, con los nombres originales cuando se encuentran en los metadatos del objeto.
- **Objetos_originales:** copia de cada parte incrustada leída del Word, incluso si no se ha podido interpretar.
- **Imagenes_y_previsualizaciones:** recursos gráficos almacenados por Word.
- **Flujos_OLE:** flujos binarios para inspección manual de objetos no reconocidos, o todos los flujos si se solicita.
- **Informe_extraccion.json:** resumen, relaciones, vínculos externos, objetos recuperados y avisos.
- **Inventario_archivos.csv:** inventario de archivos escritos, método de extracción, tamaño y SHA-256.

No se sobrescriben resultados anteriores: las ejecuciones repetidas crean carpetas numeradas. Si dos archivos tienen el mismo nombre, se añade un sufijo para conservar ambos.

El código de salida es 0 cuando el procesamiento no detecta objetos sin recuperar ni errores de documento, y 1 si existen objetos pendientes de recuperación o errores. Los vínculos externos y otros avisos se detallan en el informe.

## Funcionamiento

1. Abre el documento Word como un paquete ZIP de Office Open XML.
2. Examina las partes de `word/embeddings/` y las relaciones de objetos y paquetes.
3. Identifica los tipos de archivo a partir de sus bytes, no solo por su extensión.
4. Si el objeto está en formato OLE, analiza sus flujos mediante `olefile`. Usa `oletools` para interpretar archivos empaquetados en Ole10Native.
5. Recupera los archivos identificados, preserva sus objetos originales y registra los resultados y hashes SHA-256.

El proceso no activa objetos OLE, macros ni archivos recuperados. Tampoco resuelve ni descarga vínculos externos.

## Pruebas

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Las pruebas generan sus propios archivos temporales, sin utilizar documentación real. Cubren extracción de PDF, paquetes OLE, reconocimiento y conservación de Visio y Office binarios, paquetes Office modernos, nombres duplicados, objetos desconocidos, inventario, límites de tamaño y procesamiento por lotes.

Los contenedores binarios sintéticos verifican la extracción y conservación de bytes, no el renderizado de diagramas en Visio u Office.

El flujo de GitHub Actions ejecuta las mismas pruebas en Windows y Ubuntu, con Python 3.10 y 3.12.

## Consideraciones de seguridad

- La herramienta no necesita enviar los documentos a servicios externos.
- No abras ni ejecutes automáticamente los adjuntos recuperados de documentos no confiables.
- Los hashes permiten comprobar que los archivos inventariados no han cambiado; no garantizan que su contenido sea seguro.
- El informe puede incluir nombres de archivos y rutas de vínculos internos. No publiques los documentos analizados, los resultados extraídos ni sus informes en repositorios públicos.
- El límite de tamaño es una medida de prevención frente a archivos excesivamente grandes, no un aislamiento completo. Para documentos no confiables se recomienda trabajar en un entorno aislado.

## Limitaciones

- Solo se admiten como entrada archivos Word modernos sin cifrado. Convierte un DOC antiguo a DOCX antes de utilizar la herramienta.
- Un archivo enlazado desde Word no es necesariamente parte del documento. Los vínculos se registran en el inventario, pero no se descargan ni se accede a ellos.
- El nombre original puede no existir en el contenedor. En ese caso se usa el nombre de la parte interna y una extensión identificada.
- La recuperación de un objeto OLE nativo conserva su contenedor; no garantiza que una aplicación sea capaz de renderizar un documento dañado o incompatible.
- Algunos formatos propietarios o variantes no reconocidas requieren análisis manual. Se conservan los objetos originales disponibles para facilitarlo.
- La identificación del formato por firmas no equivale a una validación de integridad completa ni a una inspección antimalware.

## Versiones

**2.0.0**

Extracción de varios documentos, detección mejorada de formatos y relaciones, inventarios JSON y CSV con SHA-256, tratamiento de nombres duplicados, opción para guardar todos los flujos OLE, límites de tamaño y pruebas automatizadas.

## Dependencias

- [olefile](https://github.com/decalage2/olefile): lectura de contenedores OLE/CFB.
- [oletools](https://github.com/decalage2/oletools): interpretación de objetos y paquetes OLE.
