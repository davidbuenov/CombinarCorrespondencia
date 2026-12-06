Attribute VB_Name = "DBVMacros"
Option Explicit
' Autor: David Bueno Vallejo
' Version: 2.1
' twitter: @davidbuenov  linkedin: davidbueno
' Contacto: https://www.mypublicinbox.com/davidbuenov
' Este codigo se encuentra actualizado en: https://github.com/davidbuenov/CombinarCorrespondencia/
' Se distribuye bajo licencia GPL v3.0 https://github.com/davidbuenov/CombinarCorrespondencia/blob/main/LICENSE


Sub IniciarCombinarCorrespondencia()
'
' Inicia la aplicacion mostrando el formulario
'
    FCombinarCorrespondencia.Show

End Sub

' Se llama con los parametros recogidos en el formulario que seran las variables que
' se utilicen para generar las diferentes alternativas de generacion de los archivos.
' Los parametros son:
' enviarCorreo - Booleano indica si hay que enviar correo o no
' paginasDocumento - Integer que contiene el numero de paginas de cada documento
' nombrePersonalizado - Boolean que indica si hay que usar un nombre personalizado (DBV_NOMBRE) o generico
' obPass1 - Boolean true si no hay contrasena
' obPass2 - Boolean true si hay una contrasena unica (el valor esta en contrasenaComun)
' obPass3 - Boolean true si la contrasena viene en cada pagina del documento origen (DBV_CONTRA)
' contrasenaComun - String con contrasena que se usa si obPass2 esta a true
' carpeta - donde se guardaran los documentos
' nombreDocs - nombre base de los documentos si nombrePersonalizado es Falso
' cuerpoMensaje - si enviarCorreo es True, es el cuerpo del mensaje
' asunto - si enviarCorreo es True, es el asunto del mensaje
' cuenta - si enviarCorreo es True, cuenta desde la que se envia el correo
' listaAdjuntos - si enviarCorreo es True, recibe la lista de adjuntos comunes para todos los correos
' obPdf - Boolean true si el formato a generar es .pdf y si falso hay que generar .docx
' soloBorradores - Boolean opcional: si es True guarda el correo en Borradores (.Save) en lugar de enviarlo (.Send)
Sub CombinarCorrespondencia(enviarCorreo As Boolean, paginasDocumento As Integer, _
    nombrePersonalizado As Boolean, OBPass1 As Boolean, OBPass2 As Boolean, OBPass3 As Boolean, _
    contrasenaComun As String, carpeta As String, nombreDocs As String, cuerpoMensaje As String, _
    asunto As String, cuenta As String, listaAdjuntos As Collection, OBPdf As Boolean, PdfA As Boolean, _
    formatoTexto As Boolean, enDosFases As Boolean, _
    retrasarEnvio As Boolean, retrasarPersonalizado As Boolean, fechaEnvioComun As String, _
    Optional soloBorradores As Boolean = False)

    On Error GoTo ControlErrores

    ' Declaracion de Variables
    Dim totalPaginas As Long
    Dim pagActual As Long
    Dim numDoc As Long
    Dim seccion As Long
    Dim contrasena As String
    Dim fechaEnvio As String
    Dim docPrincipal As String
    Dim nuevoDoc As Document
    Dim ficheroSalida As String
    Dim nombreBase As String
    Dim nombreActual As String
    Dim correo As String
    Dim adjuntoIndividual As String
    Dim extension As String

    ' Validacion previa de carpeta destino
    carpeta = Trim(carpeta)
    If Right(carpeta, 1) = "\" Then
        carpeta = Left(carpeta, Len(carpeta) - 1)
    End If
    If carpeta = "" Or Dir(carpeta, vbDirectory) = "" Then
        Err.Raise vbObjectError + 1000, "DBVMacros.CombinarCorrespondencia", _
            "La carpeta de destino no existe: '" & carpeta & "'."
    End If

    ' Asignacion de valores iniciales
    totalPaginas = ActiveDocument.Range.Information(wdNumberOfPagesInDocument)
    docPrincipal = ActiveDocument.Name
    nombreBase = Trim(nombreDocs)

    If (OBPass1 = False And OBPdf) Then ' ObPass1 falso y ObPdf verdadero indica uso de contrasena -> PDFCreator
        Dim fullPath As String
        Dim PDFCreatorQueue As Variant
        Dim printJob As Variant
        Dim IsPDFCreatorRunning As Boolean
        Dim rangeFrom As String
        Dim rangeTo As String
        IsPDFCreatorRunning = False
        Set PDFCreatorQueue = CreateObject("PDFCreator.JobQueue")
        If IsPDFCreatorRunning Then
            On Error GoTo ErrorPDFCreator
            PDFCreatorQueue.ReleaseCom
        End If
        PDFCreatorQueue.Initialize
        On Error GoTo ControlErrores
        Application.ActivePrinter = "PDFCreator"
    End If

    If OBPass2 Then
        contrasena = contrasenaComun
    End If

    pagActual = 1
    seccion = 1
    numDoc = 1

    Do While pagActual <= totalPaginas
        ' Reiniciar variables por documento para evitar arrastre entre paginas
        nombreActual = nombreBase
        correo = ""
        adjuntoIndividual = ""
        fechaEnvio = ""
        If OBPass3 Then contrasena = ""

        ' Extraer marcas acotadas al rango de paginas actual (en cualquier orden)
        If nombrePersonalizado Then
            nombreActual = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_NOMBRE", True)
            If nombreActual = "" Then
                Err.Raise vbObjectError + 1005, "DBVMacros.CombinarCorrespondencia", _
                    "No se ha encontrado la etiqueta DBV_NOMBRE...DBV_FIN en el documento #" & numDoc & " (pagina " & pagActual & ")."
            End If
        End If

        If enviarCorreo Then
            correo = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_CORREO", True)
            Call FCombinarCorrespondencia.Consola("Correo: " & correo, 1, True, False)

            ' Adjunto individual opcional por destinatario (DBV_ADJUNTO...DBV_FIN)
            adjuntoIndividual = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_ADJUNTO", True)
            If adjuntoIndividual <> "" Then
                adjuntoIndividual = ResolverRutaAdjunto(adjuntoIndividual, carpeta)
                Call FCombinarCorrespondencia.Consola("Adjunto individual: " & adjuntoIndividual, 1, True, False)
            End If
        End If

        If OBPass3 Then
            contrasena = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_CONTRA", True)
            Call FCombinarCorrespondencia.Consola("Usuario: " & nombreActual & " | Contrasena leida", 1, True, False)
        End If

        If retrasarEnvio Then
            If retrasarPersonalizado Then
                fechaEnvio = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_FECHA", True)
            Else
                fechaEnvio = fechaEnvioComun
            End If
            Call FCombinarCorrespondencia.Consola("Usuario: " & nombreActual & " envio retrasado a: " & fechaEnvio, 1, True, False)
        End If

        If OBPdf Then
            extension = ".pdf"
        Else
            extension = ".docx"
        End If

        If nombrePersonalizado Then
            ficheroSalida = carpeta & "\" & nombreActual & extension
        Else
            ficheroSalida = carpeta & "\" & nombreActual & numDoc & extension
        End If

        Call FCombinarCorrespondencia.Consola("Generando: " & nombreActual, 0, True, False)

        If OBPdf Then
            If OBPass1 Then ' Sin contrasena -> exportacion nativa de Word
                ActiveDocument.ExportAsFixedFormat OutputFileName:=ficheroSalida _
                    , ExportFormat:=wdExportFormatPDF, OpenAfterExport:=False, _
                    OptimizeFor:=wdExportOptimizeForPrint, Range:=wdExportFromTo, _
                    from:=pagActual, To:=pagActual + paginasDocumento - 1, _
                    Item:=wdExportDocumentContent, IncludeDocProps:=True, KeepIRM:=True, _
                    CreateBookmarks:=wdExportCreateNoBookmarks, DocStructureTags:=True, _
                    BitmapMissingFonts:=True, UseISO19005_1:=PdfA
                ChangeFileOpenDirectory carpeta
            Else ' Con contrasena -> PDFCreator
                rangeFrom = "p1" & "s" & CStr(seccion)
                rangeTo = "p" & CStr(paginasDocumento) & "s" & CStr(seccion)
                ActiveDocument.PrintOut Background:=False, Range:=wdPrintFromTo, from:=rangeFrom, To:=rangeTo

                If Not PDFCreatorQueue.WaitForJob(10) Then
                    MsgBox "DBV. No han llegado los trabajos de impresion en 10 segundos a PDFCreator."
                Else
                    Set printJob = PDFCreatorQueue.NextJob
                    printJob.SetProfileByGuid ("DefaultGuid")
                    fullPath = ficheroSalida

                    printJob.AddAction ("PdfSettings.Security")
                    printJob.SetProfileSetting "PdfSettings.Security.EncryptionLevel", "Aes128Bit"
                    printJob.SetProfileSetting "PdfSettings.Security.OwnerPassword", contrasena
                    printJob.SetProfileSetting "PdfSettings.Security.RequireUserPassword", "true"
                    printJob.SetProfileSetting "PdfSettings.Security.UserPassword", contrasena

                    printJob.ConvertTo (fullPath)
                    If (Not printJob.IsFinished Or Not printJob.IsSuccessful) Then
                        MsgBox "DBV. No se pudo generar el archivo con contrasena: " & fullPath
                    End If
                End If
                Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=paginasDocumento
            End If
        Else ' Generar documentos Word (.docx)
            With Documents(docPrincipal).Sections(seccion)
                Documents(docPrincipal).Range(Start:=.Range.Start, End:=.Range.End - 1).Select
                Selection.Copy
                Set nuevoDoc = Documents.Add
                Selection.PasteAndFormat (wdFormatOriginalFormatting)
                If OBPass1 Then
                    nuevoDoc.SaveAs2 FileName:=ficheroSalida
                Else
                    nuevoDoc.SaveAs2 FileName:=ficheroSalida, Password:=contrasena
                End If
                nuevoDoc.Close
            End With
        End If

        If enviarCorreo And (Not enDosFases) Then
            ChangeFileOpenDirectory carpeta
            EnviarCorreo3 correo:=correo, titulo:=asunto, body:=cuerpoMensaje, fichero:=ficheroSalida, _
                cuenta:=cuenta, listaAdjuntos:=listaAdjuntos, formatoTexto:=formatoTexto, _
                retrasarEnvio:=retrasarEnvio, fechaEnvio:=fechaEnvio, _
                adjuntoIndividual:=adjuntoIndividual, soloBorradores:=soloBorradores
        End If

        pagActual = pagActual + paginasDocumento
        seccion = seccion + 1
        numDoc = numDoc + 1
    Loop

    If (Not enDosFases) Then
        If enviarCorreo And soloBorradores Then
            Call FCombinarCorrespondencia.Consola("Generacion terminada. Los correos se han guardado en Borradores de Outlook para su revision.", 0, True, False)
        Else
            Call FCombinarCorrespondencia.Consola("Generacion terminada. Cuando calcules el tiempo que te has ahorrado acuerdate del autor :-)", 0, True, False)
        End If
    Else
        Call FCombinarCorrespondencia.Consola("Documentos generados. Firmelos, guardelos en la misma carpeta y pulse en el boton Fase 2. Envio.", 0, True, False)
    End If

    Exit Sub

ControlErrores:
    Dim mensaje As String
    Select Case Err.Number
        Case -2147467259
            mensaje = "EDBV. Error -2147467259 (" & Err.Description & "). Compruebe que la carpeta existe, que el archivo no esta abierto (" & ficheroSalida & ") y que Outlook tiene una cuenta y direccion validas."
        Case -2146233079
            mensaje = "EDBV. Ya existe una instancia de PDFCreator (" & Err.Description & "). Intento cerrarlo; si esta abierta la aplicacion principal debe cerrarla manualmente."
            FinalizarPDFCreator
        Case -2146232828
            mensaje = "EDBV. No se ha encontrado contrasena en el archivo (" & Err.Description & "). En cada documento debe aparecer con el formato DBV_CONTRA...DBV_FIN."
        Case Else
            mensaje = "EDBV. Error " & Err.Number & ": " & Err.Description
    End Select
    Call FCombinarCorrespondencia.Consola(mensaje, 0, True, True)
    Exit Sub

ErrorPDFCreator:
    Call FCombinarCorrespondencia.Consola("DBV. PDFCreator ya esta ejecutandose, cierrelos para continuar.", 0, True, False)
End Sub

' Obtiene el objeto Range correspondiente al bloque de paginas [pagInicio .. pagInicio + numPaginas - 1]
Private Function ObtenerRangoPaginas(ByVal doc As Document, ByVal pagInicio As Long, ByVal numPaginas As Long) As Range
    Dim rngInicio As Range
    Dim rngFin As Range
    Dim totalPags As Long

    totalPags = doc.Range.Information(wdNumberOfPagesInDocument)
    Set rngInicio = doc.GoTo(What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=pagInicio)

    If pagInicio + numPaginas <= totalPags Then
        Set rngFin = doc.GoTo(What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=pagInicio + numPaginas)
        Set ObtenerRangoPaginas = doc.Range(Start:=rngInicio.Start, End:=rngFin.Start)
    Else
        Set ObtenerRangoPaginas = doc.Range(Start:=rngInicio.Start, End:=doc.Content.End)
    End If
End Function

' Busca una marca <prefijo>*DBV_FIN dentro del bloque de paginas actual.
' Si borrar=True elimina la marca del documento; si borrar=False deja el documento intacto.
Private Function ExtraerMarca(ByVal doc As Document, ByVal pagInicio As Long, ByVal numPaginas As Long, _
                              ByVal prefijo As String, ByVal borrar As Boolean) As String
    Dim rng As Range
    Set rng = ObtenerRangoPaginas(doc, pagInicio, numPaginas)

    With rng.Find
        .ClearFormatting
        .Text = prefijo & "*DBV_FIN"
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = True
        If .Execute Then
            ExtraerMarca = QuitarMarcas(rng.Text, prefijo)
            If borrar Then
                rng.Delete
            End If
        Else
            ExtraerMarca = ""
        End If
    End With
End Function

' Quita el prefijo de inicio y el sufijo DBV_FIN, limpiando espacios y saltos de linea accidentales
Private Function QuitarMarcas(ByVal cadena As String, Optional ByVal prefijo As String = "") As String
    Dim inicio As Long
    Dim largoPrefijo As Long
    Dim resultado As String

    If prefijo <> "" Then
        largoPrefijo = Len(prefijo)
    Else
        largoPrefijo = 10 ' Compatibilidad con marcas de 10 caracteres (DBV_NOMBRE, DBV_CORREO, DBV_CONTRA)
    End If

    inicio = largoPrefijo + 1
    If Len(cadena) >= largoPrefijo + 7 Then
        resultado = Mid(cadena, inicio, Len(cadena) - largoPrefijo - 7)
    Else
        resultado = ""
    End If

    resultado = Replace(resultado, vbCr, "")
    resultado = Replace(resultado, vbLf, "")
    resultado = Replace(resultado, Chr(7), "")
    QuitarMarcas = Trim(resultado)
End Function

' Resuelve una ruta de adjunto individual: si es relativa, la combina con la carpeta destino
Private Function ResolverRutaAdjunto(ByVal rutaAdjunto As String, ByVal carpetaBase As String) As String
    rutaAdjunto = Trim(rutaAdjunto)
    If rutaAdjunto = "" Then
        ResolverRutaAdjunto = ""
    ElseIf InStr(rutaAdjunto, ":") > 0 Or Left(rutaAdjunto, 2) = "\\" Then
        ResolverRutaAdjunto = rutaAdjunto
    Else
        If Left(rutaAdjunto, 1) = "\" Then
            ResolverRutaAdjunto = carpetaBase & rutaAdjunto
        Else
            ResolverRutaAdjunto = carpetaBase & "\" & rutaAdjunto
        End If
    End If
End Function

Private Sub FinalizarPDFCreator()
    Dim PDFCreatorQueue As Variant
    Set PDFCreatorQueue = CreateObject("PDFCreator.JobQueue")
    PDFCreatorQueue.ReleaseCom
    Call FCombinarCorrespondencia.Consola("DBV. Objeto PDFCreator liberado correctamente. Pulse de nuevo Aceptar.", 0, True, False)
End Sub

Public Sub pruebaMarcas()
    Dim cadena As String
    cadena = "DBV_NOMBREDavid Bueno VallejoDBV_FIN"
    MsgBox QuitarMarcas(cadena, "DBV_NOMBRE")
End Sub

' Para que esto funcione hay que activar en Herramientas-->Referencias "Microsoft Outlook 16.0 Object Library"
Private Sub EnviarCorreo3(ByVal correo As String, ByVal titulo As String, ByVal body As String, _
    ByVal fichero As String, ByVal cuenta As String, ByVal listaAdjuntos As Collection, _
    ByVal formatoTexto As Boolean, ByVal retrasarEnvio As Boolean, ByVal fechaEnvio As String, _
    Optional ByVal adjuntoIndividual As String = "", Optional ByVal soloBorradores As Boolean = False)

    Dim olApp As Outlook.Application
    Dim olMail As Outlook.MailItem
    Dim olAccount As Outlook.Account
    Dim adjunto As Variant
    Dim cuentaEncontrada As Boolean

    ' Validaciones previas claras antes de invocar Outlook
    correo = Trim(correo)
    If correo = "" Then
        Err.Raise vbObjectError + 1001, "DBVMacros.EnviarCorreo3", _
            "No se ha encontrado direccion de correo (etiqueta DBV_CORREO...DBV_FIN) para el archivo: " & fichero
    End If

    If fichero = "" Or Dir(fichero) = "" Then
        Err.Raise vbObjectError + 1002, "DBVMacros.EnviarCorreo3", _
            "No se encuentra el archivo principal a adjuntar: " & fichero
    End If

    If adjuntoIndividual <> "" Then
        If Dir(adjuntoIndividual) = "" Then
            Err.Raise vbObjectError + 1003, "DBVMacros.EnviarCorreo3", _
                "No se encuentra el archivo adjunto individual (DBV_ADJUNTO): " & adjuntoIndividual
        End If
    End If

    Set olApp = CreateObject("Outlook.Application")
    Set olMail = olApp.CreateItem(olMailItem)

    cuentaEncontrada = False
    For Each olAccount In olApp.Session.Accounts
        If LCase(Trim(olAccount.SmtpAddress)) = LCase(Trim(cuenta)) Then
            cuentaEncontrada = True
            With olMail
                .To = correo
                .Subject = titulo
                If retrasarEnvio And Trim(fechaEnvio) <> "" Then
                    .DeferredDeliveryTime = fechaEnvio
                End If
                If (Not formatoTexto) Then
                    .BodyFormat = olFormatHTML
                    ' La aplicacion es gratuita, por favor manten la referencia al autor. Gracias
                    .HTMLBody = "<HTML><BODY>" & body & "<br /><br /><hr><small>Correo generado con DBV Combinar Correspondencia @davidbuenov</small></BODY></HTML>"
                Else
                    ' La aplicacion es gratuita, por favor manten la referencia al autor. Gracias
                    .body = body & vbCrLf & vbCrLf & "Correo generado con DBV Combinar Correspondencia @davidbuenov"
                End If

                .Attachments.Add fichero

                ' Adjunto individual especifico de este destinatario (si existe DBV_ADJUNTO)
                If adjuntoIndividual <> "" Then
                    If LCase(adjuntoIndividual) <> LCase(fichero) Then
                        .Attachments.Add adjuntoIndividual
                    End If
                End If

                ' Adjuntos comunes seleccionados en el formulario
                For Each adjunto In listaAdjuntos
                    .Attachments.Add CStr(adjunto)
                Next adjunto

                .SendUsingAccount = olAccount
                If soloBorradores Then
                    .Save
                Else
                    .Send
                End If
            End With
            Exit For
        End If
    Next olAccount

    If Not cuentaEncontrada Then
        Err.Raise vbObjectError + 1004, "DBVMacros.EnviarCorreo3", _
            "No se ha encontrado la cuenta de Outlook '" & cuenta & "' entre las cuentas activas. Seleccione una cuenta valida."
    End If
End Sub

'-----------------------------------------------------------------------------------------------------------------------------------------

' Fase 2: envia los documentos ya generados/firmados leyendo las marcas del documento original SIN borrarlas
Sub EnviarFirmados(paginasDocumento As Integer, nombrePersonalizado As Boolean, carpeta As String, _
    nombreDocs As String, cuerpoMensaje As String, asunto As String, cuenta As String, _
    listaAdjuntos As Collection, OBPdf As Boolean, formatoTexto As Boolean, _
    retrasarEnvio As Boolean, retrasarPersonalizado As Boolean, fechaEnvioComun As String, _
    extensionFirmados As String, Optional soloBorradores As Boolean = False)

    On Error GoTo ControlErrores

    Dim totalPaginas As Long
    Dim pagActual As Long
    Dim numDoc As Long
    Dim ficheroSalida As String
    Dim nombreBase As String
    Dim nombreActual As String
    Dim fechaEnvio As String
    Dim correo As String
    Dim adjuntoIndividual As String
    Dim extension As String

    carpeta = Trim(carpeta)
    If Right(carpeta, 1) = "\" Then
        carpeta = Left(carpeta, Len(carpeta) - 1)
    End If
    If carpeta = "" Or Dir(carpeta, vbDirectory) = "" Then
        Err.Raise vbObjectError + 1000, "DBVMacros.EnviarFirmados", _
            "La carpeta de origen no existe: '" & carpeta & "'."
    End If

    totalPaginas = ActiveDocument.Range.Information(wdNumberOfPagesInDocument)
    nombreBase = Trim(nombreDocs)

    pagActual = 1
    numDoc = 1

    Do While pagActual <= totalPaginas
        ' Reiniciar variables por documento
        nombreActual = nombreBase
        correo = ""
        adjuntoIndividual = ""
        fechaEnvio = ""

        ' En Fase 2 leemos las marcas SIN borrarlas (borrar:=False) para mantener el documento intacto
        If nombrePersonalizado Then
            nombreActual = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_NOMBRE", False)
            If nombreActual = "" Then
                Err.Raise vbObjectError + 1005, "DBVMacros.EnviarFirmados", _
                    "No se ha encontrado la etiqueta DBV_NOMBRE...DBV_FIN en el documento #" & numDoc & " (pagina " & pagActual & ")."
            End If
        End If

        correo = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_CORREO", False)
        Call FCombinarCorrespondencia.Consola("Correo: " & correo, 1, True, False)

        adjuntoIndividual = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_ADJUNTO", False)
        If adjuntoIndividual <> "" Then
            adjuntoIndividual = ResolverRutaAdjunto(adjuntoIndividual, carpeta)
            Call FCombinarCorrespondencia.Consola("Adjunto individual: " & adjuntoIndividual, 1, True, False)
        End If

        If retrasarEnvio Then
            If retrasarPersonalizado Then
                fechaEnvio = ExtraerMarca(ActiveDocument, pagActual, paginasDocumento, "DBV_FECHA", False)
            Else
                fechaEnvio = fechaEnvioComun
            End If
            Call FCombinarCorrespondencia.Consola("Usuario: " & nombreActual & " envio retrasado a: " & fechaEnvio, 1, True, False)
        End If

        If OBPdf Then
            extension = ".pdf"
        Else
            extension = ".docx"
        End If

        If nombrePersonalizado Then
            ficheroSalida = carpeta & "\" & nombreActual & extensionFirmados & extension
        Else
            ficheroSalida = carpeta & "\" & nombreActual & numDoc & extensionFirmados & extension
        End If

        Call FCombinarCorrespondencia.Consola("Leyendo: " & nombreActual, 0, True, False)

        ChangeFileOpenDirectory carpeta
        EnviarCorreo3 correo:=correo, titulo:=asunto, body:=cuerpoMensaje, fichero:=ficheroSalida, _
            cuenta:=cuenta, listaAdjuntos:=listaAdjuntos, formatoTexto:=formatoTexto, _
            retrasarEnvio:=retrasarEnvio, fechaEnvio:=fechaEnvio, _
            adjuntoIndividual:=adjuntoIndividual, soloBorradores:=soloBorradores

        pagActual = pagActual + paginasDocumento
        numDoc = numDoc + 1
    Loop

    If soloBorradores Then
        Call FCombinarCorrespondencia.Consola("Correos guardados en Borradores de Outlook para su revision. El documento original se ha mantenido intacto.", 0, True, False)
    Else
        Call FCombinarCorrespondencia.Consola("Documentos enviados. El programador se alegra de haberte sido de utilidad.", 0, True, False)
    End If

    Exit Sub

ControlErrores:
    Dim mensaje As String
    Select Case Err.Number
        Case -2147467259
            mensaje = "EDBV. Error -2147467259 (" & Err.Description & "). Compruebe que la carpeta existe, que el archivo existe y no esta bloqueado (" & ficheroSalida & ") y que Outlook tiene una cuenta y direccion validas."
        Case -2146233079
            mensaje = "EDBV. Ya existe una instancia de PDFCreator (" & Err.Description & "). Intento cerrarlo; si esta abierta la aplicacion principal debe cerrarla manualmente."
            FinalizarPDFCreator
        Case -2146232828
            mensaje = "EDBV. No se ha encontrado contrasena en el archivo (" & Err.Description & ")."
        Case Else
            mensaje = "EDBV. Error " & Err.Number & ": " & Err.Description
    End Select
    Call FCombinarCorrespondencia.Consola(mensaje, 0, True, True)
    Exit Sub

ErrorPDFCreator:
    Call FCombinarCorrespondencia.Consola("DBV. PDFCreator ya esta ejecutandose, cierrelos para continuar.", 0, True, False)
End Sub
