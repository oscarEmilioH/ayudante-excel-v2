# Logistic Control — Módulo 01: Depuración y tabla dinámica de inventario

Aplicación web estática construida con HTML, CSS y JavaScript. No requiere PHP, Node.js, base de datos ni servidor backend.

## Archivos

- `index.html`: estructura de la aplicación.
- `style.css`: diseño adaptable a computadora y móvil, con tema naranja claro.
- Bootstrap 5.3.9: componentes y utilidades de interfaz cargados desde jsDelivr.
- `script.js`: lectura del Excel, detección de columnas, depuración y resumen tipo tabla dinámica.

## Cómo ejecutarla

1. Descarga y descomprime `logistic-control-js.zip`.
2. Abre la carpeta.
3. Haz doble clic en `index.html` para abrirla con Chrome o Edge.
4. Conéctate a internet para cargar Bootstrap 5.3.9 y SheetJS desde jsDelivr.
5. Selecciona tu Excel y presiona **Depurar, crear tabla dinámica y descargar Excel**.

## Flujo de procesamiento

La aplicación aplica secuencialmente los filtros de Ubicación, Descripción y Código. Después construye una tabla resumen tipo tabla dinámica utilizando únicamente los registros que sobrevivieron a los filtros.

## Estructura del Excel de salida

El archivo descargado contiene tres hojas:

1. **Inventario depurado**: todos los registros que superaron los filtros.
2. **Tabla dinámica**: filas = Código y Descripción; columnas = Ubicación; valores = suma de Cantidad en inventario. No incluye la columna final ni la fila final de Total general.
3. **Resumen**: filas eliminadas por filtro, filas conservadas, detalle por regla de descripción y métricas de la tabla dinámica.

La hoja de tabla dinámica se construye como una matriz agregada calculada dentro del Excel, con columnas separadas para Código y Descripción, intersecciones sin datos en blanco, nombres de ubicación sin `/Existencias` y sin totales generales. No es todavía un objeto nativo de tabla dinámica de Excel con caché de campos y panel para arrastrar y reorganizar campos.

## Requisitos de encabezados

El sistema detecta los encabezados por su nombre, sin depender de la letra o posición de columna. Requiere:

- `Ubicación`
- `Código` o `Producto` (el segundo se renombra como `Código` en el archivo resultante)
- `Descripción`
- `Cantidad en inventario`

La cantidad debe estar almacenada como número en Excel para obtener sumas fiables. También se admiten algunas representaciones numéricas en texto (por ejemplo, `1,234.50` o `1.234,50`). Los textos no reconocidos se contabilizan como cero en la tabla dinámica.

## Reglas de depuración

### Ubicación

Se excluyen las 64 ubicaciones configuradas en `LOCATION_EXCLUSIONS`, mediante coincidencia exacta sin distinguir mayúsculas/minúsculas ni tildes.

### Descripción

Se excluyen coincidencias de Q Design, MYM, Facenco, Olympia, Ultra, Conceps o Concepts, Modern/Moderna, Bonjour, PSH, FLU y ACC. Las marcas se identifican como términos completos para evitar coincidencias parciales no deseadas. En el caso de Modern, `MODERNO` no se trata como la marca `MODERN`, siguiendo lo observado en el video. Se conservan las excepciones indicadas:

- Facenco: almohadas.
- Olympia: almohadas.
- Ultra: almohadas, celulares y tabletas.
- Q Design: se elimina siempre, incluyendo variantes Q DESIGN, Q-DESIGN, Q_DESIGN, Q.DESIGN y QDESIGN.
- Modern/Moderna: se conservan las almohadas.
- Bonjour: almohadas y salas.

Q Design no tiene excepciones. Las demás excepciones solo eximen de la regla de su marca correspondiente. Una fila que coincida con otra regla de exclusión puede ser eliminada por esa otra regla.

### Código

Se excluye cualquier fila cuyo código contenga `AC00`, sin distinguir mayúsculas/minúsculas.

## Privacidad

El archivo se lee y procesa localmente en el navegador. No se transmite a un servidor y el archivo original no se modifica. SheetJS se carga desde CDN, por lo que se necesita conexión a internet al abrir la aplicación, salvo que posteriormente se aloje la biblioteca localmente.


## Ajustes de coincidencia de descripciones (auditoría de diciembre de 2026)

- Q Design elimina también la escritura `Q DESING` (además de `Q DESIGN` y variantes con separadores).
- El filtro `Ultra` busca el texto contenido `ultra`, por lo que detecta `ULTRAVIOLETA` y `ULTRAPEDIC`, manteniendo las excepciones de almohadas, celulares y tabletas.
- El filtro `ACC` busca el texto contenido `acc`, por lo que detecta descripciones como `ACCESORIO`.

Estas reglas replican el filtro de Excel por contenido de texto observado en la comparación entre la depuración manual y la del sistema.
