Attribute VB_Name = "FCombinarCorrespondencia"
Attribute VB_Base = "0{DB27D462-C0CB-4ECF-9E5C-FAA30FA38DFD}{8055F12C-2FDD-4438-AE7E-CE0BA5D4B983}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
' Autor: David Bueno Vallejo
' Version: 2.1
' twitter: @davidbuenov linkedin: davidbueno
' Contacto: https://www.mypublicinbox.com/davidbuenov
' Este codigo se encuentra actualizado en: https://github.com/davidbuenov/CombinarCorrespondencia/
' Se distribuye bajo licencia GPL v3.0 https://github.com/davidbuenov/CombinarCorrespondencia/blob/main/LICENSE

' Declaracion de variables y constantes
Private Const depuracion As Boolean = False ' Verdadero si estamos depurando (saldran mas mensajes y el boton Pruebas)
Private comboFechasCreados As Boolean       ' Verdadero si se han creado los combobox de fechas
Private listaSeleccionados As New Collection ' Guarda la lista de archivos adjuntos comunes
Private listaDias As New Collection          ' Guarda la lista de dias del calendario
Private cbSoloBorradores As MSForms.CheckBox ' Checkbox dinamico para modo "Solo guardar en Borradores"

' Es necesario declarar ShellExecute como seguro para poder incluir enlaces en el formulario a la ayuda
Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
            ByVal hwnd As LongPtr, ByVal lpOperation As String, ByVal lpFile As String, _
            ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As LongPtr


Private Sub Autor_Click()
    ShellExecute 0, "Open", "https://www.linkedin.com/in/davidbueno/", "", "", 1
End Sub

' Devuelve True si esta marcado el checkbox "Solo guardar en Borradores"
Private Function SoloBorradoresActivo() As Boolean
    If Not cbSoloBorradores Is Nothing Then
        SoloBorradoresActivo = CBool(cbSoloBorradores.Value)
    Else
        SoloBorradoresActivo = False
    End If
End Function

' Se activa al pulsar el boton Aceptar
' Lee todos los parametros del formulario e inicia el proceso de combinacion.
Private Sub BAceptar_Click()
    GenerarCombinacion enDosFases:=False
End Sub

Private Sub GenerarCombinacion(enDosFases As Boolean)
    TBConsola.SetFocus

    Dim textoContrasena As String
    If OBPass1 Then
        textoContrasena = "Sin contrasena"
    ElseIf OBPass2 Then
        textoContrasena = "Contrasena unica: " & TBContrasenaComun.Text
    Else
        textoContrasena = "Contrasena personalizada (etiqueta DBV_CONTRA...DBV_FIN en el documento)."
    End If

    TBConsola.Text = "Iniciando ejecucion con los siguientes parametros..." & vbCrLf & _
        "Envio correo: " & CStr(CBEnviarCorreo.Value) & _
        IIf(CBEnviarCorreo.Value And SoloBorradoresActivo(), " (Solo Borradores)", "") & vbCrLf & _
        "Paginas por documento: " & TBPaginasDocumento.Value & vbCrLf & _
        "Nombres personalizados: " & CStr(CBNombrePersonalizado.Value) & vbCrLf & _
        textoContrasena & vbCrLf

    Dim fechaEnvioComun As String
    If RBRetrasarGeneral.Value Then
        fechaEnvioComun = CStr(CDate(CStr(CBDia.Value & "/" & CBMes.Value & "/" & CBAnyo.Value & " " & CBHora.Value & ":" & CBMinuto.Value)))
    Else
        fechaEnvioComun = "Sin fecha definida"
    End If

    DBVMacros.CombinarCorrespondencia enviarCorreo:=CBEnviarCorreo.Value, paginasDocumento:=CInt(TBPaginasDocumento.Value), _
        nombrePersonalizado:=CBNombrePersonalizado.Value, OBPass1:=OBPass1.Value, OBPass2:=OBPass2.Value, _
        OBPass3:=OBPass3.Value, contrasenaComun:=TBContrasenaComun.Text, carpeta:=TBCarpetaDestino.Value, _
        nombreDocs:=TBNombreDocs.Value, cuerpoMensaje:=TBCorreo.Text, asunto:=TBAsunto.Value, cuenta:=ComboCorreo.Value, _
        listaAdjuntos:=listaSeleccionados, OBPdf:=OBPdf.Value, PdfA:=CBPDFA.Value, formatoTexto:=OBFormatoTexto.Value, _
        enDosFases:=enDosFases, retrasarEnvio:=CBRetrasarEnvios.Value, retrasarPersonalizado:=RBRetrasarPersonalizado.Value, _
        fechaEnvioComun:=fechaEnvioComun, soloBorradores:=SoloBorradoresActivo()
End Sub

Private Sub CrearListaDias()
    Dim i As Integer
    For i = 1 To 31
        CBDia.AddItem CStr(i)
    Next i
End Sub

Private Sub CrearListaMeses()
    Dim i As Integer
    For i = 1 To 12
        CBMes.AddItem CStr(i)
    Next i
End Sub

Private Sub CrearListaAnyos()
    Dim i As Integer
    For i = 2021 To 2040
        CBAnyo.AddItem CStr(i)
    Next i
End Sub

Private Sub CrearListaHoras()
    Dim i As Integer
    For i = 0 To 23
        CBHora.AddItem Format(i, "00")
    Next i
End Sub

Private Sub CrearListaMinutos()
    Dim i As Integer
    For i = 0 To 59
        CBMinuto.AddItem Format(i, "00")
    Next i
End Sub

Private Sub BAdjuntar_Click()
    Dim fd As FileDialog
    Dim elemSel As Variant
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        If .Show = -1 Then
            For Each elemSel In .SelectedItems
                listaSeleccionados.Add Item:=elemSel
                TBAdjuntos.Text = TBAdjuntos.Text & elemSel & vbCrLf
                TBAdjuntos.SetFocus
            Next elemSel
        End If
    End With
    Set fd = Nothing
End Sub

' Borra la lista de adjuntos de la pantalla y de la coleccion listaSeleccionados
Private Sub BBorrar_Click()
    Dim i As Integer
    TBAdjuntos.Text = ""
    For i = 1 To listaSeleccionados.Count
        listaSeleccionados.Remove 1
    Next i
End Sub

' Boton para salir de la aplicacion
Private Sub BCancelar_Click()
    Me.Hide
End Sub

' Boton ayuda que lleva a la pagina de Ayuda en GitHub Pages
Private Sub Ayuda_Click()
    ShellExecute 0, "Open", "https://davidbuenov.github.io/CombinarCorrespondencia/Ayuda.html", "", "", 1
End Sub

Private Sub BCarpetaDestino_Click()
    Dim fd As FileDialog
    Dim elemSel As Variant
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    With fd
        If .Show = -1 Then
            For Each elemSel In .SelectedItems
                TBCarpetaDestino.Value = elemSel
            Next elemSel
        End If
    End With
    Set fd = Nothing
End Sub

' Limpia la consola
Private Sub BClearConsola_Click()
    TBConsola.Text = ""
End Sub

Private Sub BFase1_Click()
    GenerarCombinacion enDosFases:=True
End Sub

Private Sub BFase2_Click()
    TBConsola.SetFocus

    Dim fechaEnvioComun As String
    If RBRetrasarGeneral.Value Then
        fechaEnvioComun = CStr(CDate(CStr(CBDia.Value & "/" & CBMes.Value & "/" & CBAnyo.Value & " " & CBHora.Value & ":" & CBMinuto.Value)))
    Else
        fechaEnvioComun = "Sin fecha definida"
    End If

    TBConsola.Text = "Iniciando Fase 2 (Envio) con los siguientes parametros..." & vbCrLf & _
        "Envio correo: " & CStr(CBEnviarCorreo.Value) & _
        IIf(SoloBorradoresActivo(), " (Solo Borradores)", "") & vbCrLf & _
        "Nombres personalizados: " & CStr(CBNombrePersonalizado.Value) & vbCrLf

    DBVMacros.EnviarFirmados paginasDocumento:=CInt(TBPaginasDocumento.Value), nombrePersonalizado:=CBNombrePersonalizado.Value, _
        carpeta:=TBCarpetaDestino.Value, nombreDocs:=TBNombreDocs.Value, cuerpoMensaje:=TBCorreo.Text, asunto:=TBAsunto.Value, _
        cuenta:=ComboCorreo.Value, listaAdjuntos:=listaSeleccionados, OBPdf:=OBPdf.Value, formatoTexto:=OBFormatoTexto.Value, _
        retrasarEnvio:=CBRetrasarEnvios.Value, retrasarPersonalizado:=RBRetrasarPersonalizado.Value, _
        fechaEnvioComun:=fechaEnvioComun, extensionFirmados:=TBExtension.Value, soloBorradores:=SoloBorradoresActivo()
End Sub

Private Sub BIrFormuarioSoloEnviar_Click()
    EnviarFirmados.Show
End Sub

' Acciones cuando se pulsa el checkbox de enviar correo
Public Sub CBEnviarCorreo_Click()
    If CBEnviarCorreo.Value = True Then
        ComboCorreo.Visible = True
        FRetrasarEnvios.Visible = True
        If Not cbSoloBorradores Is Nothing Then cbSoloBorradores.Visible = True
        TBCorreo.Enabled = True
        TBAsunto.Enabled = True
        If ComboCorreo.ListCount = 0 Then
            Dim olApp As Outlook.Application
            Set olApp = CreateObject("Outlook.Application")
            Dim olAccount As Outlook.Account
            For Each olAccount In olApp.Session.Accounts
                ComboCorreo.AddItem olAccount.SmtpAddress
            Next olAccount
            If ComboCorreo.ListCount > 0 Then
                ComboCorreo.ListIndex = 0
                Call Consola("Cuentas de Outlook leidas correctamente (" & ComboCorreo.ListCount & ").", 0, True, False)
            Else
                Call Consola("Aviso: no se encontraron cuentas configuradas en Outlook.", 0, True, True)
            End If
        End If
    Else
        ComboCorreo.Visible = False
        FRetrasarEnvios.Visible = False
        If Not cbSoloBorradores Is Nothing Then cbSoloBorradores.Visible = False
        TBCorreo.Enabled = False
        TBAsunto.Enabled = False
    End If
End Sub

' Acciones cuando se pulsa el checkbox de nombre personalizado
Private Sub CBNombrePersonalizado_Click()
    If CBNombrePersonalizado.Value = True Then
        LNombreDocs.Visible = False
        TBNombreDocs.Visible = False
    Else
        LNombreDocs.Visible = True
        TBNombreDocs.Visible = True
    End If
End Sub

' Boton de pruebas que se activa cuando depuracion es True
Private Sub BPruebas_Click()
    Dim fechaGenerada As Date
    fechaGenerada = CDate(CStr(CBDia.Value & "/" & CBMes.Value & "/" & CBAnyo.Value & " " & CBHora.Value & ":" & CBMinuto.Value))
    MsgBox fechaGenerada
End Sub

Private Sub CommandButton1_Click()
End Sub

Private Sub CBRetrasarEnvios_Click()
    If CBRetrasarEnvios.Value Then
        RBRetrasarGeneral.Visible = True
        RBRetrasarPersonalizado.Visible = True
        RBRetrasarGeneral.Value = True
        RBRetrasarGeneral_Click
    Else
        RBRetrasarGeneral.Visible = False
        RBRetrasarPersonalizado.Visible = False
        RBRetrasarPersonalizado_Click
    End If
End Sub

Private Sub FrCorreos_Click()
End Sub

' El boton que todos deben pulsar y nadie ha pulsado para que el autor sea feliz. Se el primero :-)
Private Sub LDonar_Click()
    ShellExecute 0, "Open", "https://www.paypal.com/donate?hosted_button_id=J5DXQN5VCBTVE", "", "", 1
End Sub

Private Sub OBDocx_Click()
    CBPDFA.Visible = False
End Sub

Private Sub OBFormatoHTML_Click()
    TBCorreo.Text = "<h1>Titulo del Mensaje</h1>" & vbCrLf & "Puede escribir el mensaje en HTML a continuacion algunos ejemplos de lo que puede usar:" & vbCrLf & "<b>Texto en Negrita</b> <i>Yo saldre en cursiva</i>. Lista de productos:" & vbCrLf & "<ul><li>Producto1</li><li>Producto2</li></ul> " & vbCrLf & "Ahora vera como insertar una imagen viendo la mejor aplicacion del mundo. Yo :-)" & vbCrLf & "<img src='https://raw.githubusercontent.com/davidbuenov/CombinarCorrespondencia/main/Imagenes/FormularioCombinar.jpg' />" & vbCrLf & "Atentamente, " & vbCrLf & "David Bueno"
End Sub

Private Sub OBFormatoTexto_Click()
    TBCorreo.Text = "Buenos dias," & vbCrLf & "Le adjunto su documento." & vbCrLf & vbCrLf & "Atentamente, " & vbCrLf & "David Bueno"
End Sub

' Radio de no usar contrasena
Private Sub OBPass1_Click()
    TextoPass.Caption = "Los archivos generados no tendran contrasena"
    LabelContrasenaComun.Visible = False
    TBContrasenaComun.Visible = False
End Sub

' Radio de contrasena unica
Private Sub OBPass2_Click()
    TextoPass.Caption = "La contrasena se usara para todos los archivos"
    LabelContrasenaComun.Visible = True
    TBContrasenaComun.Visible = True
    LabelContrasenaComun.Enabled = True
    TBContrasenaComun.Enabled = True
    CBPDFA.Value = False
End Sub

' Radio de contrasena cogida del documento
Private Sub OBPass3_Click()
    LabelContrasenaComun.Visible = False
    TBContrasenaComun.Visible = False
    LabelContrasenaComun.Enabled = False
    TBContrasenaComun.Enabled = False
    CBPDFA.Value = False
    TextoPass.Caption = "La contrasena se indicara en cada documento (DBV_CONTRA...DBV_FIN)"
End Sub

' Recibe mensajes para mostrar por la consola
Public Sub Consola(ByVal mensaje As String, ByVal nivel As Integer, ByVal enConsola As Boolean, ByVal enMsgBox As Boolean)
    If depuracion Or nivel = 0 Then
        If enConsola Then
            TBConsola.SelStart = Len(TBConsola.Text)
            TBConsola.Text = TBConsola.Text & vbCrLf & mensaje
            TBConsola.SetFocus
        End If
        If enMsgBox Then
            MsgBox mensaje
        End If
    End If
End Sub

Private Sub OptionButton2_Click()
End Sub

Private Sub OBPdf_Click()
    CBPDFA.Visible = True
End Sub

Private Sub RBEnviosGeneral_Click()
End Sub

Private Sub RBRetrasarGeneral_Click()
    Dim fechaActual As Date
    If Not comboFechasCreados Then
        CrearListaDias
        CrearListaMeses
        CrearListaAnyos
        CrearListaHoras
        CrearListaMinutos
        comboFechasCreados = True
    End If

    fechaActual = Now()
    CBDia.Value = CStr(Day(fechaActual))
    CBMes.Value = CStr(Month(fechaActual))
    CBAnyo.Value = CStr(Year(fechaActual))
    CBHora.Value = Format(Hour(fechaActual), "00")
    CBMinuto.Value = Format(Minute(fechaActual), "00")

    CBDia.Visible = True
    CBMes.Visible = True
    CBAnyo.Visible = True
    CBHora.Visible = True
    CBMinuto.Visible = True
End Sub

Private Sub RBRetrasarPersonalizado_Click()
    CBDia.Visible = False
    CBMes.Visible = False
    CBAnyo.Visible = False
    CBHora.Visible = False
    CBMinuto.Visible = False
End Sub

Private Sub TBCarpetaDestino_Change()
End Sub

Private Sub TBCorreo_Change()
End Sub

Private Sub ToggleButton1_Click()
End Sub

Private Sub TBExtension_Change()
End Sub

Private Sub TBFases_Click()
    If TBFases.Value Then
        TBFases.Caption = "2 Fases"
        BFase1.Visible = True
        BFase2.Visible = True
        BAceptar.Visible = False
        LabelExtension.Visible = True
        TBExtension.Visible = True
    Else
        TBFases.Caption = "1 Fase"
        BFase1.Visible = False
        BFase2.Visible = False
        BAceptar.Visible = True
        LabelExtension.Visible = False
        TBExtension.Visible = False
    End If
End Sub

' Crea dinamicamente el checkbox "Solo guardar en Borradores" dentro del marco de Correos
Private Sub CrearCheckboxBorradores()
    On Error Resume Next
    Set cbSoloBorradores = FrCorreos.Controls.Add("Forms.CheckBox.1", "CBSoloBorradores", True)
    If Not cbSoloBorradores Is Nothing Then
        With cbSoloBorradores
            .Caption = "Solo guardar en Borradores (revisar antes de enviar)"
            .ControlTipText = "Si esta marcado, los correos se guardan en Borradores de Outlook en lugar de enviarse inmediatamente."
            .Left = TBAsunto.Left
            .Top = TBAsunto.Top + TBAsunto.Height + 3
            .Width = 240
            .Height = 16
            .Value = False
            .Visible = CBEnviarCorreo.Value
            .BackStyle = fmBackStyleTransparent
            .ForeColor = RGB(0, 51, 102)
            .Font.Name = "Segoe UI"
            .Font.Size = 8.5
        End With
    End If
    On Error GoTo 0
End Sub

' Aplica el lavado de cara Flat UI (v2.1) respetando la distribucion de controles de los videotutoriales
Private Sub AplicarEstiloFlatUI()
    On Error Resume Next
    Dim ctrl As MSForms.Control
    Dim colorPrimario As Long
    Dim colorTexto As Long
    Dim colorEnlace As Long
    Dim colorFondoCard As Long
    Dim colorBordeSuave As Long
    Dim colorBotonSec As Long

    colorPrimario = RGB(0, 51, 102)      ' #003366 Azul corporativo
    colorTexto = RGB(30, 41, 59)         ' #1E293B Gris pizarra oscuro
    colorEnlace = RGB(0, 102, 204)       ' #0066CC Azul enlace
    colorFondoCard = RGB(248, 250, 252)  ' #F8FAFC Fondo suave de tarjetas
    colorBordeSuave = RGB(203, 213, 225) ' #CBD5E1 Borde plano sutil
    colorBotonSec = RGB(226, 232, 240)   ' #E2E8F0 Boton secundario

    Me.Caption = "DBV Combinar Correspondencia v2.1"
    Me.BackColor = RGB(255, 255, 255)

    For Each ctrl In Me.Controls
        ctrl.Font.Name = "Segoe UI"

        Select Case TypeName(ctrl)
            Case "Frame"
                ctrl.BackColor = colorFondoCard
                ctrl.ForeColor = colorPrimario
                ctrl.SpecialEffect = fmSpecialEffectFlat
                ctrl.BorderStyle = fmBorderStyleSingle
                ctrl.BorderColor = colorBordeSuave

            Case "TextBox"
                If ctrl.Name = "TBConsola" Then
                    ctrl.BackColor = RGB(15, 23, 42)
                    ctrl.ForeColor = RGB(74, 222, 128)
                    ctrl.Font.Name = "Consolas"
                    ctrl.Font.Size = 9
                    ctrl.SpecialEffect = fmSpecialEffectFlat
                    ctrl.BorderStyle = fmBorderStyleSingle
                    ctrl.BorderColor = RGB(51, 65, 85)
                Else
                    ctrl.BackColor = RGB(255, 255, 255)
                    ctrl.ForeColor = colorTexto
                    ctrl.SpecialEffect = fmSpecialEffectFlat
                    ctrl.BorderStyle = fmBorderStyleSingle
                    ctrl.BorderColor = colorBordeSuave
                End If

            Case "ComboBox"
                ctrl.BackColor = RGB(255, 255, 255)
                ctrl.ForeColor = colorTexto
                ctrl.SpecialEffect = fmSpecialEffectFlat
                ctrl.BorderStyle = fmBorderStyleSingle
                ctrl.BorderColor = colorBordeSuave

            Case "CheckBox", "OptionButton"
                ctrl.BackStyle = fmBackStyleTransparent
                ctrl.ForeColor = colorTexto

            Case "Label"
                ctrl.BackStyle = fmBackStyleTransparent
                If ctrl.Name = "Autor" Or ctrl.Name = "LDonar" Or ctrl.Name = "Ayuda" Then
                    ctrl.ForeColor = colorEnlace
                ElseIf ctrl.Font.Size >= 14 Then
                    ' Titulo principal del formulario
                    ctrl.ForeColor = colorPrimario
                    ctrl.SpecialEffect = fmSpecialEffectFlat
                Else
                    ctrl.ForeColor = colorTexto
                End If

            Case "CommandButton"
                Select Case ctrl.Name
                    Case "BAceptar", "BFase1", "BFase2"
                        ctrl.BackColor = colorPrimario
                        ctrl.ForeColor = RGB(255, 255, 255)
                        ctrl.Font.Bold = True
                    Case "BCancelar", "BPruebas"
                        ctrl.BackColor = colorBotonSec
                        ctrl.ForeColor = colorTexto
                    Case Else
                        ' Botones de icono (carpeta, adjuntar, borrar, limpiar consola)
                        ctrl.BackColor = RGB(241, 245, 249)
                        ctrl.ForeColor = colorTexto
                End Select

            Case "ToggleButton"
                ctrl.BackColor = RGB(241, 245, 249)
                ctrl.ForeColor = colorPrimario
                ctrl.Font.Bold = True
        End Select
    Next ctrl

    If Not cbSoloBorradores Is Nothing Then
        cbSoloBorradores.ForeColor = colorPrimario
    End If
    On Error GoTo 0
End Sub

' Procedimiento de inicializacion del formulario. Se ejecuta automaticamente al inicio.
Private Sub UserForm_Initialize()
    Me.Ayuda.ControlTipText = "Ir a la Ayuda"
    Me.Ayuda.MousePointer = fmMousePointerHelp
    BPruebas.Visible = depuracion ' El boton solo se muestra en modo depuracion
    CrearCheckboxBorradores
    AplicarEstiloFlatUI
    Call Consola("Bienvenido a DBV Combinar Correspondencia v2.1...", 0, True, False)
    TBCorreo.Text = "Buenos dias," & vbCrLf & "Le adjunto su documento." & vbCrLf & vbCrLf & "Atentamente, " & vbCrLf & "David Bueno"
    comboFechasCreados = False
    CBRetrasarEnvios_Click ' Deshabilitamos los combos de fecha y radio de retraso de envios
    FRetrasarEnvios.Visible = CBEnviarCorreo.Value
End Sub
