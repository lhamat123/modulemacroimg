# Ajuste de texto cuadrado en todas las imágenes de Word (macro VBA)

Macro para Microsoft Word que pone el ajuste de texto **Cuadrado** a todas las imágenes del documento de una vez, en lugar de cambiarlas una a una desde *Formato › Ajustar texto*.

Todo vive en **un solo módulo** con **una sola macro**: `AjustarImagenesACuadrado`.

## Características

- Aplica el ajuste **Cuadrado** a todas las imágenes del texto principal.
- Convierte las imágenes **en línea** en flotantes (una imagen en línea no admite ajuste de texto) y después les aplica el ajuste.
- Todo el cambio se guarda como **un único paso**: un solo **Ctrl + Z** lo deshace entero.
- Si una imagen no admite el cambio, la salta y la cuenta; el resto sigue.
- Avisa si no hay documento abierto, si está en Vista protegida o si está protegido contra edición.
- Al terminar muestra un resumen: imágenes cambiadas, cuántas estaban en línea y cuántas no se pudieron modificar.
- No necesita el permiso «Confiar en el acceso al modelo de objetos de proyectos de VBA».

## Requisitos

- Microsoft Word de escritorio para Windows, con macros VBA.

## Montarla desde cero (paso a paso)

### 1. Decide dónde vivirá la macro

| Opción | Dónde funciona |
|---|---|
| En un documento (`.docm`) | Solo con ese documento abierto. Ideal para probar. |
| En **Normal.dotm** | En todos tus documentos. Lo más cómodo para el uso diario. |

### 2. Muestra la pestaña Programador

*Archivo › Opciones › Personalizar cinta* y marca **Programador** en la columna derecha.

### 3. Permite las macros

*Archivo › Opciones › Centro de confianza › Configuración del Centro de confianza › Configuración de macros* y elige **Deshabilitar todas las macros con notificación**.

### 4. Abre el editor de VBA

Pulsa **Alt + F11** (o *Programador › Visual Basic*). Si no ves el panel Proyecto, ábrelo con **Ctrl + R**.

### 5. Selecciona el proyecto de destino

En el panel Proyecto, haz clic en **Normal** (todos tus documentos) o en **Project (NombreDelDocumento)** (solo ese documento).

### 6. Crea el módulo y pega el código

*Insertar › Módulo*, y pega el contenido de `AjustarImagenesACuadrado.bas`.

Alternativa: en el editor, *Archivo › Importar archivo…* y elige el `.bas`.

Si ya tienes otras macros, pégala en un módulo nuevo: cada macro es independiente.

### 7. Guarda

- **Si la pusiste en un documento:** guárdalo como *Documento de Word habilitado para macros (\*.docm)*. En un `.docx` la macro se pierde.
- **Si la pusiste en Normal:** al cerrar Word, acepta guardar los cambios en la plantilla.

### 8. Ejecútala

Abre el documento con las imágenes, pulsa **Alt + F8**, elige `AjustarImagenesACuadrado` y pulsa *Ejecutar*. Al terminar verás un resumen.

### 9. Revisa y acelera tu flujo

Si algo no te gusta, **Ctrl + Z** lo deshace todo de una vez.

Para lanzarla más rápido, añádela a la barra de acceso rápido (*Archivo › Opciones › Barra de herramientas de acceso rápido › Macros*) o asígnale un atajo (*Archivo › Opciones › Personalizar cinta › Métodos abreviados de teclado: Personalizar*, categoría *Macros*).

## Configuración

Al inicio de la macro hay dos constantes:

```vba
Const INCLUIR_FORMAS As Boolean = False      ' True = también cuadros de texto y otras formas
Const CONVERTIR_EN_LINEA As Boolean = True   ' False = no toca las imágenes en línea
```

## Solución de problemas

**Las macros están deshabilitadas o no pasa nada.**
- Barra amarilla: pulsa *Habilitar contenido*. Vista protegida: *Habilitar edición*.
- Si descargaste el documento de internet: clic derecho sobre el archivo › *Propiedades* › marca *Desbloquear*.
- Si guardaste como `.docx`, la macro no se conserva. Guarda como `.docm`.

**Dice que el documento está protegido.** Quita la protección en *Revisar › Restringir edición › Suspender protección* y vuelve a ejecutarla.

**Algunas imágenes no se han cambiado.** El resumen final indica cuántas. Suelen ser objetos que no son imágenes normales o que Word no deja convertir. Cámbialas a mano: *Formato › Ajustar texto › Cuadrado*.

**Las imágenes se han movido de sitio.** Al pasar de en línea a flotante, Word ancla la imagen al párrafo y puede desplazarse. Pulsa Ctrl + Z para deshacer todo, o pon `CONVERTIR_EN_LINEA` a `False`.

**El texto queda muy estrecho junto a una imagen.** Reduce el tamaño de la imagen o muévela hacia el centro.

**No cambia las imágenes de encabezados y pies de página.** Solo recorre el texto principal.

**Desinstalar.** En el editor, clic derecho sobre el módulo › *Quitar Módulo*. Si le asignaste un atajo o un botón, quítalo en *Personalizar cinta* o en la barra de acceso rápido.

## Limitaciones

- Solo recorre las imágenes del texto principal, no las de encabezados, pies de página ni notas.
- Al convertir una imagen en línea a flotante, puede desplazarse un poco.
- Pensada para Word de escritorio en Windows. En Mac puede comportarse distinto y Word online no ejecuta macros.

## Relacionada

[Macro para rotar y voltear imágenes en Word](https://lhamat123.github.io/rotar-imagenes-word/): recorre las imágenes una a una con botones.

## Licencia

MIT
