Attribute VB_Name = "AjustarImagenesACuadrado"
' ============================================================
'  MACRO: pone el ajuste de texto "Cuadrado" a todas las imágenes
'  del documento (las imágenes en línea se pasan a flotantes).
'  Un solo Ctrl + Z deshace todo el cambio.
' ============================================================
Sub AjustarImagenesACuadrado()
    Const INCLUIR_FORMAS As Boolean = False      ' True = también cuadros de texto y otras formas
    Const CONVERTIR_EN_LINEA As Boolean = True   ' False = no toca las imágenes en línea

    Dim doc As Document
    Dim s As Shape, conv As Shape
    Dim i As Long, hechas As Long, convertidas As Long, fallos As Long
    Dim esImagen As Boolean, principal As Boolean

    If Documents.Count = 0 Then
        MsgBox "No hay ningún documento abierto, o está en Vista protegida." & vbCrLf & _
               "Pulsa 'Habilitar edición' y vuelve a intentarlo.", vbExclamation
        Exit Sub
    End If
    Set doc = ActiveDocument

    If doc.ProtectionType <> wdNoProtection Then
        MsgBox "El documento está protegido contra edición. Quita la protección e inténtalo de nuevo.", vbExclamation
        Exit Sub
    End If

    If doc.Shapes.Count + doc.InlineShapes.Count = 0 Then
        MsgBox "No hay imágenes en el documento.", vbInformation
        Exit Sub
    End If

    On Error GoTo Fallo
    Application.UndoRecord.StartCustomRecord "Imágenes: ajuste cuadrado"   ' un solo Ctrl+Z lo deshace todo
    Application.ScreenUpdating = False

    ' ---------- Imágenes flotantes ----------
    For Each s In doc.Shapes
        principal = False
        On Error Resume Next
        principal = (s.Anchor.StoryType = wdMainTextStory)   ' ignora encabezados, pies y notas
        Err.Clear
        On Error GoTo Fallo

        If principal Then
            esImagen = (s.Type = msoPicture Or s.Type = msoLinkedPicture)
            If esImagen Or INCLUIR_FORMAS Then
                On Error Resume Next
                s.WrapFormat.Type = wdWrapSquare
                If Err.Number = 0 Then hechas = hechas + 1 Else fallos = fallos + 1
                Err.Clear
                On Error GoTo Fallo
            End If
        End If
    Next s

    ' ---------- Imágenes en línea: se pasan a flotantes con ajuste cuadrado ----------
    If CONVERTIR_EN_LINEA Then
        For i = doc.InlineShapes.Count To 1 Step -1
            esImagen = (doc.InlineShapes(i).Type = wdInlineShapePicture Or _
                        doc.InlineShapes(i).Type = wdInlineShapeLinkedPicture)
            If esImagen Or INCLUIR_FORMAS Then
                Set conv = Nothing
                On Error Resume Next
                Set conv = doc.InlineShapes(i).ConvertToShape
                If Not conv Is Nothing Then conv.WrapFormat.Type = wdWrapSquare
                If Err.Number = 0 And Not conv Is Nothing Then
                    hechas = hechas + 1: convertidas = convertidas + 1
                Else
                    fallos = fallos + 1
                End If
                Err.Clear
                On Error GoTo Fallo
            End If
        Next i
    End If

Salir:
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    MsgBox "Imágenes con ajuste cuadrado: " & hechas & vbCrLf & _
           "  (de ellas, " & convertidas & " estaban en línea y ahora son flotantes)" & _
           IIf(fallos > 0, vbCrLf & "No se pudieron cambiar: " & fallos, ""), vbInformation
    Exit Sub

Fallo:
    MsgBox "La macro se detuvo por un error:" & vbCrLf & Err.Description, vbExclamation
    Resume Salir
End Sub
