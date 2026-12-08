# Rotar y voltear imágenes en Word (macro VBA)

Macro para Microsoft Word que recorre las imágenes de un documento una a una y permite **rotar** y **voltear** cada una con botones, sin salir del documento.

Todo vive en **un solo módulo**: la ventana de botones se crea por código al ejecutar la macro y se borra al terminar. No hay que insertar ningún UserForm a mano. En Alt+F8 solo aparece una macro: `RotarEInvertirImagenes`.

## Características

- Ventana con botones que se queda abierta mientras ves la imagen seleccionada en el documento.
- Acciones combinables y repetibles sobre la imagen actual:
  - Rotar 90° a la izquierda
  - Rotar 90° a la derecha
  - Rotar 180°
  - Flip horizontal
  - Flip vertical
- Navegación hacia delante y hacia atrás (**< Anterior** / **Siguiente >**), con contador "Imagen X de N".
- Empieza en la imagen seleccionada o, si no hay ninguna, en la primera desde el cursor hacia abajo (y si no hay ninguna después, en la última).
- Las imágenes se ordenan por su posición en el documento.
- Las imágenes **en línea** solo se convierten a flotantes si les aplicas una acción. Si solo pasas por ellas, quedan intactas.
- Atajo **Ctrl + Mayús + Y** que la propia macro se asigna la primera vez que se ejecuta.
- Comprueba que el documento esté cargado y estable antes de empezar, y se protege contra errores comunes.
- Al cerrar la ventana con la **X** se termina la macro. Lo ya aplicado se queda.

## Requisitos

- Microsoft Word de escritorio para Windows, con macros VBA.
- Permiso en el Centro de confianza para que la macro cree la ventana por código (se explica en el paso 3 de la guía).

## Montarla desde cero (paso a paso)

### 1. Decide dónde vivirá la macro

| Opción | Dónde funciona |
|---|---|
| En un documento (`.docm`) | Solo con ese documento abierto. Ideal para probar. |
| En **Normal.dotm** | En todos tus documentos. Lo más cómodo para el uso diario. |

### 2. Muestra la pestaña Programador

*Archivo › Opciones › Personalizar cinta* y marca **Programador** en la columna derecha.

### 3. Permite las macros y el acceso al proyecto VBA

*Archivo › Opciones › Centro de confianza › Configuración del Centro de confianza › Configuración de macros*:

- Elige **Deshabilitar todas las macros con notificación**.
- Marca **Confiar en el acceso al modelo de objetos de proyectos de VBA**. Es imprescindible: sin este permiso la ventana de botones no se puede crear.

### 4. Abre el editor de VBA

Pulsa **Alt + F11** (o *Programador › Visual Basic*). Si no ves el panel Proyecto, ábrelo con **Ctrl + R**.

### 5. Selecciona el proyecto de destino

En el panel Proyecto, haz clic en **Normal** (todos tus documentos) o en **Project (NombreDelDocumento)** (solo ese documento).

### 6. Crea el módulo y pega el código

*Insertar › Módulo*, y pega el contenido de `RotarEInvertirImagenes.bas`.

Alternativa: en el editor, *Archivo › Importar archivo…* y elige el `.bas`.

> Si tenías versiones anteriores, quita primero esos módulos (clic derecho › *Quitar Módulo* › *No* a exportar). Así en Alt+F8 solo aparece una macro.

### 7. Guarda

- **Si la pusiste en un documento:** guárdalo como *Documento de Word habilitado para macros (\*.docm)*. En un `.docx` la macro se pierde.
- **Si la pusiste en Normal:** al cerrar Word, acepta guardar los cambios en la plantilla.

### 8. Ejecútala la primera vez

**Alt + F8**, elige `RotarEInvertirImagenes` y pulsa *Ejecutar*. En ese momento se asigna sola el atajo **Ctrl + Mayús + Y**.

### 9. Úsala a diario

Abre el documento, espera a que cargue y pulsa **Ctrl + Mayús + Y**. Rota o voltea con los botones, pasa a la siguiente con **Siguiente >** y cierra con la **X** cuando termines.

## Configuración

Al inicio de `Procesar` hay una constante:

```vba
Const SOLO_IMAGENES As Boolean = False
```

- `False`: recorre imágenes, cuadros de texto y otras formas.
- `True`: recorre solo imágenes (`msoPicture` y `msoLinkedPicture`).

Para cambiar el atajo, sustituye `wdKeyY` por otra letra en `AsegurarAtajo`.

## Qué comprueba antes de empezar

- Que haya un documento abierto y no esté en Vista protegida.
- Que el documento no esté protegido contra edición.
- Que el número de páginas y de imágenes sea estable y que no haya guardado ni impresión en segundo plano (espera hasta 60 segundos).
- Que la macro no se esté ejecutando ya. Si quedó bloqueada por un corte, se libera sola.

Si ocurre un error, se muestra el mensaje, se cierra la ventana, se borra el formulario temporal y se libera la macro para poder volver a lanzarla.

## Solución de problemas

**Sale "No se pudo crear la ventana".** Falta el permiso del paso 3. Márcalo, cierra y abre Word y vuelve a ejecutar.

**Las macros están deshabilitadas o no pasa nada.**
- Barra amarilla: pulsa *Habilitar contenido*. Vista protegida: *Habilitar edición*.
- Si descargaste el documento de internet: clic derecho sobre el archivo › *Propiedades* › marca *Desbloquear*.
- Si guardaste como `.docx`, la macro no se conserva. Guarda como `.docm`.

**En Alt+F8 salen varias macros y debería salir una.**
1. Abre el editor y revisa cuántos módulos hay en la carpeta *Módulos*.
2. Quita los antiguos y deja solo el del código nuevo.
3. Busca con Ctrl + F el texto `Sub ` en el proyecto actual. Solo `RotarEInvertirImagenes` debe estar sin `Private`.
4. En Alt+F8, cambia *Macros en:* a tu documento. Comprueba que no esté duplicada en Normal y en el documento.

**Ctrl + Mayús + Y no hace nada.**
- Ejecútala una vez desde Alt+F8 para que se asigne.
- Si está en un `.docm`, el atajo solo funciona con ese documento abierto.
- Prueba otra letra en `AsegurarAtajo`, o asígnalo a mano en *Archivo › Opciones › Personalizar cinta › Métodos abreviados de teclado: Personalizar* (categoría *Macros*).

**Dice que el documento tarda demasiado en cargarse.** Espera a que Word termine de paginar y guardar, y vuelve a lanzarla.

**La ventana quedó abierta o la macro se cortó.** Ciérrala con la X. En la siguiente ejecución se limpia sola el formulario temporal `frmTmpImg`.

**No encuentra imágenes.** Solo recorre las del texto principal, no las de encabezados, pies ni notas.

**Desinstalar.** En el editor, clic derecho sobre el módulo › *Quitar Módulo*. El atajo se quita en *Métodos abreviados de teclado: Personalizar*.

## Limitaciones

- Solo recorre las imágenes del texto principal, no las de encabezados, pies de página ni notas.
- Al rotar o voltear una imagen en línea, esta pasa a ser flotante y puede cambiar su ajuste de texto.
- Pensada para Word de escritorio en Windows. En Mac el acceso al proyecto VBA por código puede comportarse distinto, y Word online no ejecuta macros.

## Licencia

MIT

## Relacionada

[Macro para poner el ajuste de texto Cuadrado a todas las imágenes](https://lhamat123.github.io/convimgcuadradaword/)
