Attribute VB_Name = "RotarEInvertirImagenes"
Public gAccion As String
Public gEjecutando As Boolean
Public gDoc As Document

' ============================================================
'  MACRO ÚNICA: rota y voltea imágenes una a una
'  La primera vez que se ejecuta deja asignado Ctrl + Mayús + Y
' ============================================================
Sub RotarEInvertirImagenes()
    Dim f As Object
    
    If gEjecutando Then
        If FormularioAbierto Then Exit Sub   ' de verdad está en marcha
        gEjecutando = False                  ' quedó bloqueada: se libera
    End If
    gEjecutando = True
    
    On Error GoTo Fallo
    AsegurarAtajo
    If DocumentoListo Then Procesar
    
Limpiar:
    On Error Resume Next
    Application.StatusBar = False
    For Each f In VBA.UserForms
        If f.Name = "frmTmpImg" Then Unload f
    Next f
    BorrarFormulario
    gEjecutando = False
    Exit Sub
    
Fallo:
    MsgBox "La macro se detuvo por un error:" & vbCrLf & Err.Description, vbExclamation
    Resume Limpiar
End Sub

' ============================================================
'  ATAJO: se asigna solo, una vez
' ============================================================
Private Sub AsegurarAtajo()
    Dim kc As Long, comp As Object, ruta As String, l As Long
    Dim cmd As String, ctxAnterior As Object
    
    On Error GoTo salir
    kc = BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyY)
    
    Set ctxAnterior = CustomizationContext
    CustomizationContext = ThisDocument
    
    ' Si ya está asignado a esta macro, no hace nada
    cmd = ""
    On Error Resume Next
    cmd = FindKey(kc).Command
    On Error GoTo salir
    If InStr(1, cmd, "RotarEInvertirImagenes", vbTextCompare) > 0 Then GoTo salir
    
    ' Busca el nombre completo de la macro (proyecto.módulo.macro)
    ruta = "RotarEInvertirImagenes"
    On Error Resume Next
    For Each comp In ThisDocument.VBProject.VBComponents
        l = 0
        l = comp.CodeModule.ProcStartLine("RotarEInvertirImagenes", 0)
        If l > 0 Then
            ruta = ThisDocument.VBProject.Name & "." & comp.Name & ".RotarEInvertirImagenes"
            Exit For
        End If
    Next comp
    On Error GoTo salir
    
    FindKey(kc).Clear
    KeyBindings.Add KeyCategory:=wdKeyCategoryMacro, Command:=ruta, KeyCode:=kc
    Application.StatusBar = "Atajo asignado: Ctrl + Mayús + Y"
    
salir:
    On Error Resume Next
    If Not ctxAnterior Is Nothing Then CustomizationContext = ctxAnterior
End Sub

' ============================================================
'  COMPROBACIÓN: documento cargado y estable
' ============================================================
Private Function DocumentoListo() As Boolean
    Dim t As Single, t0 As Single
    Dim p1 As Long, p2 As Long, s1 As Long, s2 As Long
    
    DocumentoListo = False
    
    If Documents.Count = 0 Or Windows.Count = 0 Then
        MsgBox "No hay ningún documento abierto, o está en Vista protegida." & vbCrLf & _
               "Pulsa 'Habilitar edición' y vuelve a intentarlo.", vbExclamation
        Exit Function
    End If
    
    Set gDoc = ActiveDocument
    
    If gDoc.ProtectionType <> wdNoProtection Then
        MsgBox "El documento está protegido contra edición. Quita la protección e inténtalo de nuevo.", vbExclamation
        Exit Function
    End If
    
    Application.StatusBar = "Esperando a que el documento termine de cargar..."
    t = Timer
    
    Do
        p1 = gDoc.ComputeStatistics(wdStatisticPages)
        s1 = gDoc.Shapes.Count + gDoc.InlineShapes.Count
        
        t0 = Timer
        Do While Timer - t0 < 0.4 And Timer >= t0
            DoEvents
        Loop
        
        p2 = gDoc.ComputeStatistics(wdStatisticPages)
        s2 = gDoc.Shapes.Count + gDoc.InlineShapes.Count
        
        If p1 = p2 And s1 = s2 _
           And Application.BackgroundSavingStatus = 0 _
           And Application.BackgroundPrintingStatus = 0 Then
            Exit Do
        End If
        
        If Timer < t Then t = Timer
        If Timer - t > 60 Then
            MsgBox "El documento tarda demasiado en cargarse. Espera un momento e inténtalo otra vez.", vbExclamation
            Exit Function
        End If
    Loop
    
    Application.StatusBar = False
    DocumentoListo = True
End Function

Private Function DocValido() As Boolean
    Dim s As String
    On Error Resume Next
    s = gDoc.Name
    DocValido = (Err.Number = 0 And s <> "")
    Err.Clear
End Function

Private Function FormularioAbierto() As Boolean
    Dim f As Object
    For Each f In VBA.UserForms
        If f.Name = "frmTmpImg" Then FormularioAbierto = True
    Next f
End Function

' ============================================================
'  PROCESO PRINCIPAL
' ============================================================
Private Sub Procesar()
    Const SOLO_IMAGENES As Boolean = False   ' True = ignora cuadros de texto y otras formas
    
    Dim frm As Object
    Dim items() As Object, pos() As Long
    Dim oS As Shape, oI As InlineShape, conv As Shape
    Dim n As Long, k As Long, j As Long, idx As Long, ini As Long
    Dim tmpO As Object, tmpP As Long
    Dim selName As String, selInline As Boolean, selPos As Long
    Dim encontrado As Boolean
    
    ' ---------- Recoger imágenes del texto principal ----------
    n = gDoc.Shapes.Count + gDoc.InlineShapes.Count
    If n = 0 Then MsgBox "No hay imágenes en el documento.", vbInformation: Exit Sub
    ReDim items(1 To n): ReDim pos(1 To n)
    n = 0
    
    For Each oS In gDoc.Shapes
        If oS.Anchor.StoryType = 1 Then   ' wdMainTextStory
            If Not SOLO_IMAGENES Or oS.Type = msoPicture Or oS.Type = msoLinkedPicture Then
                n = n + 1
                Set items(n) = oS
                pos(n) = oS.Anchor.Start
            End If
        End If
    Next oS
    For Each oI In gDoc.InlineShapes
        n = n + 1
        Set items(n) = oI
        pos(n) = oI.Range.Start
    Next oI
    
    If n = 0 Then MsgBox "No hay imágenes en el documento.", vbInformation: Exit Sub
    
    ' ---------- Ordenar por posición en el documento ----------
    For k = 1 To n - 1
        For j = k + 1 To n
            If pos(j) < pos(k) Then
                tmpP = pos(k): pos(k) = pos(j): pos(j) = tmpP
                Set tmpO = items(k): Set items(k) = items(j): Set items(j) = tmpO
            End If
        Next j
    Next k
    
    ' ---------- Imagen de inicio: la seleccionada o la siguiente al cursor ----------
    On Error Resume Next
    If Selection.Type = 8 Then selName = Selection.ShapeRange(1).Name            ' wdSelectionShape
    If Selection.Type = 7 Then selInline = True: selPos = Selection.InlineShapes(1).Range.Start  ' wdSelectionInlineShape
    On Error GoTo 0
    
    For k = 1 To n
        If selName <> "" And TypeName(items(k)) = "Shape" Then
            If items(k).Name = selName Then ini = k: encontrado = True: Exit For
        ElseIf selInline And TypeName(items(k)) = "InlineShape" Then
            If pos(k) = selPos Then ini = k: encontrado = True: Exit For
        End If
    Next k
    If Not encontrado Then
        ini = n   ' si no hay ninguna después del cursor, empieza en la última
        For k = 1 To n
            If pos(k) >= Selection.Start Then ini = k: Exit For
        Next k
    End If
    
    ' ---------- Ventana ----------
    If Not CrearFormulario Then Exit Sub
    Set frm = VBA.UserForms.Add("frmTmpImg")
    frm.Show vbModeless
    
    idx = ini
    Do
        If Not DocValido Then Exit Do   ' el documento se cerró
        
        frm.lblInfo.Caption = "Imagen " & idx & " de " & n
        frm.btnAnt.Enabled = (idx > 1)
        frm.btnSig.Caption = IIf(idx = n, "Terminar", "Siguiente >")
        
        On Error Resume Next
        If Not ActiveDocument Is gDoc Then gDoc.Activate
        items(idx).Select
        ActiveWindow.ScrollIntoView Selection.Range
        On Error GoTo 0
        
        Esperar
        
        Select Case gAccion
            Case "ROT90D", "ROT90I", "ROT180", "FLIPH", "FLIPV"
                ' Si es en línea, se convierte a flotante la primera vez que se toca
                If TypeName(items(idx)) = "InlineShape" Then
                    Set conv = Nothing
                    On Error Resume Next
                    Set conv = items(idx).ConvertToShape
                    On Error GoTo 0
                    If Not conv Is Nothing Then Set items(idx) = conv
                End If
                If TypeName(items(idx)) = "Shape" Then
                    Aplicar items(idx), gAccion
                    On Error Resume Next
                    items(idx).Select
                    On Error GoTo 0
                End If
            Case "ANT"
                If idx > 1 Then idx = idx - 1
            Case "SIG"
                If idx = n Then Exit Do
                idx = idx + 1
            Case "CANCELAR"
                Exit Do
        End Select
    Loop
End Sub

Private Sub Aplicar(s As Shape, accion As String)
    Dim r As Single
    On Error Resume Next
    Select Case accion
        Case "ROT90D": r = s.Rotation + 90
        Case "ROT90I": r = s.Rotation + 270
        Case "ROT180": r = s.Rotation + 180
        Case "FLIPH":  s.Flip msoFlipHorizontal: Exit Sub
        Case "FLIPV":  s.Flip msoFlipVertical: Exit Sub
    End Select
    If r >= 360 Then r = r - 360
    s.Rotation = r
    On Error GoTo 0
End Sub

Private Sub Esperar()
    gAccion = ""
    Do While gAccion = ""
        DoEvents
        ' Si la ventana desapareció o se cerró el documento, salir sin colgarse
        If Not FormularioAbierto Or Not DocValido Then gAccion = "CANCELAR"
    Loop
End Sub

Private Sub BorrarFormulario()
    Dim vbp As Object
    On Error Resume Next
    Set vbp = Application.VBE.ActiveVBProject
    vbp.VBComponents.Remove vbp.VBComponents("frmTmpImg")
    On Error GoTo 0
End Sub

Private Function CrearFormulario() As Boolean
    Dim vbp As Object, comp As Object, d As Object, c As Object
    Dim cod As String
    
    On Error GoTo errAcceso
    Set vbp = Application.VBE.ActiveVBProject
    BorrarFormulario
    
    Set comp = vbp.VBComponents.Add(3)   ' 3 = UserForm
    comp.Name = "frmTmpImg"
    comp.Properties("Caption") = "Imágenes"
    comp.Properties("Width") = 190
    comp.Properties("Height") = 190
    Set d = comp.Designer
    
    Set c = d.Controls.Add("Forms.Label.1", "lblInfo")
    c.Left = 12: c.Top = 8: c.Width = 160: c.Height = 16
    c.Font.Bold = True
    
    Set c = d.Controls.Add("Forms.CommandButton.1", "btnAnt")
    c.Caption = "< Anterior"
    c.Left = 12: c.Top = 30: c.Width = 76: c.Height = 24
    
    Set c = d.Controls.Add("Forms.CommandButton.1", "btnSig")
    c.Caption = "Siguiente >"
    c.Left = 96: c.Top = 30: c.Width = 76: c.Height = 24
    
    Set c = d.Controls.Add("Forms.CommandButton.1", "btnRotI")
    c.Caption = "Rotar 90° izq"
    c.Left = 12: c.Top = 64: c.Width = 76: c.Height = 24
    
    Set c = d.Controls.Add("Forms.CommandButton.1", "btnRotD")
    c.Caption = "Rotar 90° der"
    c.Left = 96: c.Top = 64: c.Width = 76: c.Height = 24
    
    Set c = d.Controls.Add("Forms.CommandButton.1", "btnRot180")
    c.Caption = "Rotar 180°"
    c.Left = 12: c.Top = 94: c.Width = 160: c.Height = 24
    
    Set c = d.Controls.Add("Forms.CommandButton.1", "btnFlipH")
    c.Caption = "Flip horizontal"
    c.Left = 12: c.Top = 124: c.Width = 76: c.Height = 24
    
    Set c = d.Controls.Add("Forms.CommandButton.1", "btnFlipV")
    c.Caption = "Flip vertical"
    c.Left = 96: c.Top = 124: c.Width = 76: c.Height = 24
    
    cod = "Private Sub UserForm_Initialize()" & vbCrLf & _
          "  Me.StartUpPosition = 0: Me.Left = 20: Me.Top = 120" & vbCrLf & _
          "End Sub" & vbCrLf & _
          "Private Sub btnAnt_Click()" & vbCrLf & "  gAccion = ""ANT""" & vbCrLf & "End Sub" & vbCrLf & _
          "Private Sub btnSig_Click()" & vbCrLf & "  gAccion = ""SIG""" & vbCrLf & "End Sub" & vbCrLf & _
          "Private Sub btnRotI_Click()" & vbCrLf & "  gAccion = ""ROT90I""" & vbCrLf & "End Sub" & vbCrLf & _
          "Private Sub btnRotD_Click()" & vbCrLf & "  gAccion = ""ROT90D""" & vbCrLf & "End Sub" & vbCrLf & _
          "Private Sub btnRot180_Click()" & vbCrLf & "  gAccion = ""ROT180""" & vbCrLf & "End Sub" & vbCrLf & _
          "Private Sub btnFlipH_Click()" & vbCrLf & "  gAccion = ""FLIPH""" & vbCrLf & "End Sub" & vbCrLf & _
          "Private Sub btnFlipV_Click()" & vbCrLf & "  gAccion = ""FLIPV""" & vbCrLf & "End Sub" & vbCrLf & _
          "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf & _
          "  gAccion = ""CANCELAR""" & vbCrLf & "End Sub"
    comp.CodeModule.AddFromString cod
    
    CrearFormulario = True
    Exit Function
    
errAcceso:
    MsgBox "No se pudo crear la ventana." & vbCrLf & vbCrLf & _
           "Activa: Archivo > Opciones > Centro de confianza > Configuración del Centro de confianza > " & _
           "Configuración de macros > 'Confiar en el acceso al modelo de objetos de proyectos de VBA'.", _
           vbExclamation
    CrearFormulario = False
End Function
