# KROKICOL · Gestor interno V2

## Biblioteca de Formatos
La sección **Formatos** contiene nueve plantillas provenientes del archivo `FORMATOS BASE.xlsx`:
- Programación
- 1. Capellada
- 2. Correas
- 3. Planta
- 4. Pegue 1
- 5. Línea
- 6. Empaque
- Registro de Operarios
- Inventario

Cada plantilla está disponible como archivo Excel independiente y el libro completo también puede descargarse. Las plantillas se separaron conservando las hojas, celdas combinadas, estilos, fórmulas, anchos, altos y configuración de página del libro original.

Se pueden agregar archivos `.xlsx` o `.xls` a la biblioteca y retirar formatos de la lista. Los formatos añadidos y las retiradas se guardan localmente en el navegador mediante `localStorage`; no se sincronizan entre dispositivos. La biblioteca inicial viene incluida en el proyecto.

## Importante sobre exportaciones
Esta etapa implementa la biblioteca y descarga de plantillas base originales. Todavía no genera libros rellenados automáticamente con datos de Programación o de las áreas. Esa conexión se desarrollará en las siguientes etapas para conservar la plantilla exacta al exportar.

## Firebase
Se conserva Firebase Authentication. Esta versión no consulta ni modifica las colecciones Firestore existentes.

## Publicación
Subir todos los archivos y la carpeta `templates` a la raíz del hosting. Service worker actualizado a `krokicol-pwa-v19`.


## Inventario de cajas
La categoría Inventario es independiente de Programación y de las áreas de producción.
- La tabla inicial se construye con los grupos y referencias de la hoja INVENTARIO del libro base.
- Las cantidades iniciales se dejan en 0 porque la plantilla original no trae existencias cargadas.
- Los usuarios autenticados comparten cantidades y referencias mediante Firestore en `inventario_cajas`.
- Los movimientos (sumas, restas, altas y retiros de referencias) se registran en `inventario_cajas_movimientos`.
- El documento `inventario_cajas_meta/estado` muestra quién realizó el último cambio y cuándo.
- Para retirar una referencia se marca como inactiva; no se elimina su historial.
- Las cantidades no pueden quedar negativas. La modificación se realiza mediante transacción para evitar sobrescribir cambios simultáneos.
- La sincronización en vivo requiere conexión a internet y reglas de Firestore que permitan lectura/escritura a usuarios autenticados.


## Corrección de inventario (v27)
Se corrigió la referencia del documento de metadatos de Firestore: la colección `inventario_cajas_meta` y el documento `estado` ahora se construyen por separado. Esto permite registrar correctamente movimientos de entrada/salida y actualizar la marca de última modificación. Se incrementó la caché PWA a `krokicol-pwa-v27` para que los navegadores descarguen el código corregido.


## Ajuste de inventario (v28)
Las referencias I18 A, I18 BL, I18 NE, I19 BL e I19 NE se muestran como encabezados de producto con el mismo color de las categorías. No tienen número de fila ni cantidad, no suman al total y no aparecen en los selectores de modificación de cantidad ni en la administración de referencias. Se actualizó la caché PWA a `krokicol-pwa-v28`.


## Sincronización compartida de producción (v46)
- Programación, Capellada, Correas, Planta, Pegue, Línea y Registro de Operarios se sincronizan en tiempo real entre sesiones autenticadas mediante la colección `produccion_compartida` de Firestore.
- Cada grupo se almacena como un documento con el ID de su clave local. Las preferencias y biblioteca de formatos continúan siendo locales.
- La pantalla principal permite importar el respaldo JSON del supervisor. La importación agrega únicamente documentos que todavía no existan en la nube y no reemplaza documentos existentes.
- La sincronización requiere conexión a internet y reglas de Firestore que permitan lectura y escritura a usuarios autenticados en `produccion_compartida`. Si las reglas actuales no permiten esa colección, Firebase mostrará un error y será necesario ajustar las reglas en la consola.
- La combinación evita sobrescribir lotes distintos guardados desde dispositivos diferentes; para un mismo lote, debe evitarse editar simultáneamente el mismo registro desde dos dispositivos.
- Antes de usar en producción, importar el respaldo del supervisor desde la pantalla principal y verificar los lotes en más de un dispositivo.

## Inventario de material

Se incorporó el módulo **Inventario de Material**, independiente del Inventario Cajas. Cada referencia guarda color, referencia y cuatro existencias separadas: `l175` (L 1.75), `s145` (S 1.45), `l19` (L 1.9) y `s15` (S 1.5). La modificación de cantidades requiere seleccionar primero la referencia y después la medida; permite sumar o restar sin dejar existencias negativas.

El módulo sincroniza sus datos mediante las colecciones Firestore `inventario_material`, `inventario_material_movimientos` e `inventario_material_meta`. Para publicar esta versión, además de subir los archivos de la aplicación, se deben actualizar las reglas de Firestore con el contenido del archivo `firestore.rules`, pues incluye los permisos específicos del nuevo inventario. La caché PWA se actualizó a `krokicol-pwa-v62`.


## Ajuste de Pegue y Línea (v63)

- Las cantidades de **Inyectadas** se recuperan automáticamente desde Planta por lote, color y talla. Si una talla aparece en varias estaciones de Planta, se suman sus cantidades y se muestra una sola columna por talla.
- **Averiados** y **Buenos** son campos manuales e independientes; registrar averiados no modifica ni descuenta los buenos.
- Los totales de cada fila se calculan por separado. La fila **TOTAL POR TALLAS** suma únicamente los Buenos.
- El formato de Empaque continúa recibiendo los Buenos registrados manualmente en Pegue o Línea.
- Se actualizó la caché PWA a `krokicol-pwa-v63`.
Prueba de actualización de publicación - KROKI.