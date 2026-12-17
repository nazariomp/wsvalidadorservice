Imports System.Xml
Imports System.Xml.Schema
Imports System.Data.SqlClient
Imports System.IO
Imports System
Imports System.Configuration
Imports WSValidador.CLASSES.FUNCIONES.FuncionesGenerales

Class ValidaCFDI30
    Dim eleResultado As XmlElement
    Public eleValidaEstructura As XmlElement
    Public eleValidaSat As XmlElement
    Public eleContenido As XmlElement
    Dim xmlDoc As XmlDocument
    Dim strConnection As String = ConfigurationManager.ConnectionStrings("RECEPCION_ConnectionString").ConnectionString
    Dim intNoValidosSAT As Integer = 0
    Dim intNoInvalidosSAT As Integer = 0
    Dim intNoAlertasSAT As Integer = 0
    Dim intNoValidosEstructura As Integer = 0
    Dim intNoInvalidosEstructura As Integer = 0
    Dim intNoAlertasEstructura As Integer = 0
    Dim intNoValidosContenido As Integer = 0
    Dim intNoInvalidosContenido As Integer = 0
    Dim intNoAlertasContenido As Integer = 0
    Dim ns_cfdi As String = "http://www.sat.gob.mx/cfd/3"
    Dim ns_timbrado As String = "http://www.sat.gob.mx/TimbreFiscalDigital"
    Dim pathCertifidado As String = ""
    Dim flgAddenda As Boolean = False

    Public Function ValidaAtributos(ByVal _xmlDoc As XmlDocument, ByVal mapPath As String, ByVal flagValidaSello As Boolean) As String
        Dim result As String = ""
        Try
            pathCertifidado = mapPath
            xmlDoc = _xmlDoc
            '   Inicializa el XML Inicial
            CreacionDeElementosDefaults()

            If xmlDoc("Comprobante", ns_cfdi) Is Nothing Then
                Throw New Exception("Comprobante no tiene formato correcto.")
            End If

            Validaciones_SAT(flagValidaSello)
            validaciones_Estructura()
            Validaciones_Contenido()

            eleResultado.AppendChild(eleValidaSat)
            eleResultado.AppendChild(eleValidaEstructura)
            eleResultado.AppendChild(eleContenido)

            Total_ValidacionesResultado()
            result = eleResultado.OuterXml.ToString

            LimpiaVariables()

        Catch ex As Exception
            result = ex.Message
        End Try
        Return result
    End Function

    Private Sub CreacionDeElementosDefaults()
        Dim att As XmlNode
        eleResultado = xmlDoc.CreateElement("Resultado")

        att = xmlDoc.CreateAttribute("Error")
        att.Value = "False"
        eleResultado.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("MotivoError")
        att.Value = ""
        eleResultado.Attributes.Append(att)

        '   Estructura
        eleValidaEstructura = xmlDoc.CreateElement("Validaciones")

        att = xmlDoc.CreateAttribute("Nombre")
        att.Value = "Validación de Estructura"
        eleValidaEstructura.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("Error")
        att.Value = "False"
        eleValidaEstructura.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("MotivoError")
        att.Value = ""
        eleValidaEstructura.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("Estado")
        att.Value = ""
        eleValidaEstructura.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("EstadoId")
        att.Value = ""
        eleValidaEstructura.Attributes.Append(att)

        '   SAT
        eleValidaSat = xmlDoc.CreateElement("Validaciones")

        att = xmlDoc.CreateAttribute("Nombre")
        att.Value = "Validación SAT"
        eleValidaSat.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("Error")
        att.Value = "False"
        eleValidaSat.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("MotivoError")
        att.Value = ""
        eleValidaSat.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("Estado")
        att.Value = ""
        eleValidaSat.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("EstadoId")
        att.Value = ""
        eleValidaSat.Attributes.Append(att)

        '   Contenido
        eleContenido = xmlDoc.CreateElement("Validaciones")

        att = xmlDoc.CreateAttribute("Nombre")
        att.Value = "Validación de Contenido"
        eleContenido.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("Error")
        att.Value = "False"
        eleContenido.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("MotivoError")
        att.Value = ""
        eleContenido.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("Estado")
        att.Value = ""
        eleContenido.Attributes.Append(att)

        att = xmlDoc.CreateAttribute("EstadoId")
        att.Value = ""
        eleContenido.Attributes.Append(att)
    End Sub

#Region "Validacion SAT"

    Private Sub Validaciones_SAT(ByVal flagValidaSello As Boolean)
        ValidaRFC_Emisor()
        ValidaRFC_Receptor()
        Valida_noCertificado()
        ValidaFechaFactura()
        'Valida_contenidoCertificado()
        If flagValidaSello Then
            Valida_Encriptacion()
            Valida_noCertificadoTimbrado()
            'Valida_EncriptacionTimbrado()
        End If
        Total_ValidacionesSAT()
    End Sub

    Private Sub ValidaRFC_Emisor()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim rfc As String = ""
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""

        Try

            If Not xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Attributes("rfc") Is Nothing Then
                rfc = xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Attributes("rfc").Value

                If rfc.IndexOf(" ") >= 0 OrElse rfc.IndexOf("-") >= 0 Then
                    strMotivo = "El atributo rfc '" & rfc & "' contiene caracteres no válidos."
                    strEstado = "Inválido"
                    strEstadoId = "2"
                Else
                    strEstado = "Válido"
                    strMotivo = "El contenido del rfc del emisor es válido."
                    strEstadoId = "1"
                End If

            Else
                strMotivo = "No existe el atributo ""rfc"""
                strEstado = "Inválido"
                strEstadoId = "2"
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida RFC (Emisor)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el rfc del emisor no contenga guiones ni espacios."
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida RFC (Emisor)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el rfc del emisor no contenga guiones ni espacios."
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub ValidaRFC_Receptor()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim rfc As String = ""
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""

        Try

            If Not xmlDoc("Comprobante", ns_cfdi).Item("Receptor", ns_cfdi).Attributes("rfc") Is Nothing Then
                rfc = xmlDoc("Comprobante", ns_cfdi).Item("Receptor", ns_cfdi).Attributes("rfc").Value

                If rfc.IndexOf(" ") >= 0 OrElse rfc.IndexOf("-") >= 0 Then
                    strMotivo = "El atributo rfc '" & rfc & "' contiene caracteres no válidos."
                    strEstado = "Inválido"
                    strEstadoId = "2"
                Else
                    strEstado = "Válido"
                    strMotivo = "El contenido del rfc del receptor es válido."
                    strEstadoId = "1"
                End If

            Else
                strMotivo = "No existe el atributo ""rfc"""
                strEstado = "Inválido"
                strEstadoId = "2"
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida RFC (Receptor)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el rfc del receptor no contenga guiones ni espacios."
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida RFC (Receptor)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el rfc del receptor no contenga guiones ni espacios."
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub Valida_noCertificado()
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim connectObj As SqlConnection
        Dim commandObj As SqlCommand

        Try

            If xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado") Is Nothing Then
                strMotivo = "No existe el atributo noCertificado"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value.ToString.Trim = "" Then
                strMotivo = "El atributo noCertificado se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            Else
                connectObj = New SqlConnection(strConnection)
                connectObj.Open()

                commandObj = New SqlCommand("spValidaCertificado", connectObj)
                commandObj.CommandType = CommandType.StoredProcedure
                commandObj.Parameters.Add("@RFC", SqlDbType.VarChar).Value = xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Attributes("rfc").Value
                commandObj.Parameters.Add("@NoCertificado", SqlDbType.VarChar).Value = xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value
                commandObj.Parameters.Add("@FechaCFD", SqlDbType.DateTime).Value = xmlDoc("Comprobante", ns_cfdi).Attributes("fecha").Value
                strMotivo = commandObj.ExecuteScalar()
                connectObj.Close()


                If strMotivo.Trim.Length = 0 Then
                    strEstado = "Válido"
                    strMotivo = String.Format("Certificado {0} verificado en el listado del SAT", xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value)
                    strEstadoId = "1"
                Else
                    Dim strCertificadosValidos As String = ObtieneCertificadosValidos(xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Attributes("rfc").Value)
                    strMotivo = String.Format("{0}, {1}", strMotivo, strCertificadosValidos)
                    strEstado = "Inválido"
                    strEstadoId = "2"
                End If
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida noCertificado"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que tenga el atributo noCertificado"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida noCertificado"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que tenga el atributo noCertificado"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            If connectObj IsNot Nothing Then connectObj.Dispose()
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub ValidaFechaFactura()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim fecha As String = ""
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""

        Try

            If Not xmlDoc("Comprobante", ns_cfdi).Attributes("fecha") Is Nothing Then
                fecha = xmlDoc("Comprobante", ns_cfdi).Attributes("fecha").Value

                If Trim(fecha) = "" Then
                    strMotivo = "El atributo fecha no puede tener valor vacío."
                    strEstado = "Inválido"
                    strEstadoId = "2"
                ElseIf CDate(fecha) < CDate("2012-07-01") Then
                    strEstado = "Válido"
                    strMotivo = "El contenido de la fecha es válido."
                    strEstadoId = "1"
                Else
                    strEstado = "Inválido"
                    strMotivo = "El tipo de comprobante CFDI versión 3.0 no puede ser emitido con fecha posterior al 2012-Julio-01, utilice la versión 3.2 de CFDI."
                    strEstadoId = "2"
                End If

            Else
                strMotivo = "No existe el atributo ""rfc"""
                strEstado = "Inválido"
                strEstadoId = "2"
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida RFC (Emisor)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que la fecha de la factura sea la permitida para la versión CFD 3.0 (menor a 1-Julio-2012)."
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida RFC (Emisor)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el rfc del emisor no contenga guiones ni espacios."
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub Valida_contenidoCertificado()
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim NoCertificado As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        Dim strCertificadoOriginal As String = ""
        Dim strCertificadoComprobante As String = ""
        Dim pathFtp As String = ""

        Try

            If xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado") Is Nothing Then
                strMotivo = "El contenido del certificado no pudo ser validado debido a que no se proporcionó un 'noCertificado'"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value.ToString.Trim = "" Then
                strMotivo = "El contenido del certificado no pudo ser validado debido a que el atributo 'noCertificado' se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Attributes("certificado") Is Nothing Then
                strMotivo = "El comprobante no cuenta con el atributo 'certificado', el cual es opcional. por lo que su contenido no puede ser validado"
                strEstado = "Alerta"
                strEstadoId = "3"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Attributes("certificado").Value.ToString.Trim = "" Then
                strMotivo = "El contenido del certificado no pudo ser validado debido a que el atributo 'certificado' se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            Else
                '   Si no existe el archivo del certificado lo descarga a disco
                NoCertificado = xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value
                If Not File.Exists(pathCertifidado & "\" & NoCertificado & ".cer") Then
                    'pathFtp = "ftp://ftp2.sat.gob.mx/Certificados/FEA/" & obtienePathFTPCertificados(NoCertificado) & NoCertificado & ".cer"
                    pathFtp = "https://rdc.sat.gob.mx/rccf/" & obtienePathFTPCertificados(NoCertificado) & NoCertificado & ".cer"
                    CLASSES.FUNCIONES.Download(pathFtp, pathCertifidado & "\" & NoCertificado & ".cer")
                End If

                Try
                    strCertificadoOriginal = objCert.GeneraCertificado(pathCertifidado & "\" & NoCertificado & ".cer")
                    strCertificadoOriginal = formatearCertificado(strCertificadoOriginal)
                Catch ex As Exception
                    strCertificadoOriginal = ""
                End Try
                strCertificadoComprobante = xmlDoc("Comprobante", ns_cfdi).Attributes("certificado").Value

                If strCertificadoOriginal = "" Then
                    strMotivo = ""
                    strEstado = "Válido"
                    strEstadoId = "1"
                ElseIf strCertificadoOriginal <> strCertificadoComprobante Then
                    strMotivo = "El contenido del certificado es inválido."
                    strEstado = "Alerta"
                    strEstadoId = "3"
                End If

                If strMotivo.Trim.Length = 0 Then
                    strEstado = "Válido"
                    strMotivo = String.Format("El contenido del certificado es válido")
                    strEstadoId = "1"
                End If
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida el contenido del certificado"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el valor contenido dentro del atributo 'certificado' sea el mismo que el contenido del certificado del SAT"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida el contenido del certificado"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el valor contenido dentro del atributo 'certificado' sea el mismo que el contenido del certificado del SAT"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub Valida_Encriptacion()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim strCadenaOriginal As String = ""
        Dim strSello As String = ""
        Dim strCertificado As String = ""
        Dim strNoCertificado As String = ""
        Dim NoCertificado As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        Dim strCertificadoOriginal As String = ""
        Dim boolCertificado As Boolean = False

        Try

            If xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado") Is Nothing Then
                strMotivo = "El sello no pudo ser validado debido a que no se proporcionó un 'noCertificado'"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value.ToString.Trim = "" Then
                strMotivo = "El sello no pudo ser validado debido a que el atributo 'noCertificado' se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Attributes("sello") Is Nothing Then
                strMotivo = "El sello no pudo ser validado debido a que no se proporcionó un 'sello'"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Attributes("sello").Value.ToString.Trim = "" Then
                strMotivo = "El sello no pudo ser validado debido a que el atributo 'sello' se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            Else
                '   Si no existe el archivo del certificado lo descarga a disco
                NoCertificado = xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value

                If xmlDoc("Comprobante", ns_cfdi).Attributes("certificado") IsNot Nothing Then
                    strCertificadoOriginal = xmlDoc("Comprobante", ns_cfdi).Attributes("certificado").Value
                    boolCertificado = True
                Else
                    'pathFtp = "ftp://ftp2.sat.gob.mx/Certificados/FEA/" & obtienePathFTPCertificados(NoCertificado) & NoCertificado & ".cer"
                    pathFtp = "https://rdc.sat.gob.mx/rccf/" & obtienePathFTPCertificados(NoCertificado) & NoCertificado & ".cer"
                    CLASSES.FUNCIONES.Download(pathFtp, pathCertifidado & "\" & NoCertificado & ".cer")

                    VerirficaFileSize(pathCertifidado & "\" & NoCertificado & ".cer")

                    If File.Exists(pathCertifidado & "\" & NoCertificado & ".cer") Then
                        strCertificadoOriginal = objCert.GeneraCertificado(pathCertifidado & "\" & NoCertificado & ".cer")
                        strCertificadoOriginal = formatearCertificado(strCertificadoOriginal)
                        boolCertificado = True
                    End If
                End If

                If boolCertificado Then
                    strSello = xmlDoc("Comprobante", ns_cfdi).Attributes("sello").Value
                    strCertificado = strCertificadoOriginal
                    strNoCertificado = xmlDoc("Comprobante", ns_cfdi).Attributes("noCertificado").Value
                    strCadenaOriginal = GeneraCadenaOriginal(xmlDoc.InnerXml, 3)
                    strMotivo = ValidaSelloDigital(strSello, strCertificado, strCadenaOriginal, strNoCertificado)

                    If strMotivo = "Sello con digestión SHA1" Then
                        If xmlDoc("Comprobante", ns_cfdi).Attributes("fecha").Value >= "2011-01-01" Then
                            strEstado = "Válido"
                            strEstadoId = "1"
                        Else
                            strEstado = "Inválido"
                            strEstadoId = "2"
                            strMotivo += String.Format(", fecha del comprobante '{0}'. El año del comprobante debe ser a partir del 2011 para la digestion SHA1", xmlDoc("Comprobante", ns_cfdi).Attributes("fecha").Value)
                        End If
                    ElseIf strMotivo = "Sello con digestión MD5" Then
                        If xmlDoc("Comprobante", ns_cfdi).Attributes("fecha").Value < "2011-01-01" Then
                            strEstado = "Válido"
                            strEstadoId = "1"
                        Else
                            strEstado = "Inválido"
                            strEstadoId = "2"
                            strMotivo += String.Format(", fecha del comprobante '{0}'. El año del comprobante debe ser anterior al 2011 para la digestion MD5", xmlDoc("Comprobante", ns_cfdi).Attributes("fecha").Value)
                        End If
                    Else
                        strEstado = "Inválido"
                        strEstadoId = "2"
                        strMotivo = "El sello es inválido"
                    End If
                Else
                    strMotivo = "El sello no pudo ser validado debido a que no se cuenta con el atributo 'certificado'"
                    strEstado = "Alarma"
                    strEstadoId = "3"
                End If
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida Encriptación"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida el tipo encriptación del Sello"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception

            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida Encriptación"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida el tipo encriptación del Sello"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "False"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = "La encripción no se pudo validar debido a que no se encontró el certificado proporcionado."
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Alerta"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "3"
            elem.Attributes.Append(att)
        Finally
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub Valida_noCertificadoTimbrado()
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")

        Try

            If xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi) Is Nothing Then
                strMotivo = "No existe el elemento 'Complemento' en el comprobante"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado) Is Nothing Then
                strMotivo = "No existe el elemento 'TimbreFiscalDigital' en el comprobante"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("noCertificadoSAT") Is Nothing Then
                strMotivo = "No existe el atributo 'noCertificado' dentro de la información de TimbreFiscalDigital"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("noCertificadoSAT").Value.ToString.Trim = "" Then
                strMotivo = "El atributo 'noCertificado' dentro de la información de TimbreFiscalDigital se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            Else
                strEstado = "Válido"
                strMotivo = "El 'noCertificadoSAT' es válido"
                strEstadoId = "1"
            End If


            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida noCertificadoSAT (Timbrado)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el atributo 'noCertificadoSAT' del timbrado sea válido"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida noCertificadoSAT (Timbrado"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el atributo 'noCertificadoSAT' del timbrado sea válido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub Valida_EncriptacionTimbrado()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim strCadenaOriginal As String = ""
        Dim strSello As String = ""
        Dim strCertificado As String = ""
        Dim strNoCertificado As String = ""
        Dim NoCertificado As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        Dim strCertificadoOriginal As String = ""

        Try
            If xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi) Is Nothing Then
                strMotivo = "No existe el elemento 'Complemento' en el comprobante"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado) Is Nothing Then
                strMotivo = "No existe el elemento 'TimbreFiscalDigital' en el comprobante"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("noCertificadoSAT") Is Nothing Then
                strMotivo = "El sello del SAT (Timbrado) no pudo ser validado debido a que no se proporcionó un 'noCertificadoSAT'"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("noCertificadoSAT").Value.ToString.Trim = "" Then
                strMotivo = "El sello del SAT (Timbrado) no pudo ser validado debido a que el atributo 'noCertificadoSAT' se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("FechaTimbrado") Is Nothing Then
                strMotivo = "El sello del SAT (Timbrado) no pudo ser validado debido a que no se proporcionó un 'FechaTimbrado'"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("FechaTimbrado").Value.ToString.Trim = "" Then
                strMotivo = "El sello del SAT (Timbrado) no pudo ser validado debido a que el atributo 'FechaTimbrado' se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("selloSAT") Is Nothing Then
                strMotivo = "El sello del SAT (Timbrado) no pudo ser validado debido a que no se proporcionó un 'selloSAT'"
                strEstado = "Inválido"
                strEstadoId = "2"
            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("selloSAT").Value.ToString.Trim = "" Then
                strMotivo = "El sello del SAT (Timbrado) no pudo ser validado debido a que el atributo 'selloSAT' se encuentra vacío"
                strEstado = "Inválido"
                strEstadoId = "2"
            Else
                '   Si no existe el archivo del certificado lo descarga a disco
                NoCertificado = xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("noCertificadoSAT").Value

                VerirficaFileSize(pathCertifidado & "\" & NoCertificado & ".cer")

                If Not File.Exists(pathCertifidado & "\" & NoCertificado & ".cer") Then
                    'pathFtp = "ftp://ftp2.sat.gob.mx/Certificados/FEA/" & obtienePathFTPCertificados(NoCertificado) & NoCertificado & ".cer"
                    pathFtp = "https://rdc.sat.gob.mx/rccf/" & obtienePathFTPCertificados(NoCertificado) & NoCertificado & ".cer"
                    CLASSES.FUNCIONES.Download(pathFtp, pathCertifidado & "\" & NoCertificado & ".cer")
                End If

                If File.Exists(pathCertifidado & "\" & NoCertificado & ".cer") Then
                    strCertificadoOriginal = objCert.GeneraCertificado(pathCertifidado & "\" & NoCertificado & ".cer")
                    strCertificadoOriginal = formatearCertificado(strCertificadoOriginal)
                    strSello = xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("selloSAT").Value
                    strCertificado = strCertificadoOriginal
                    strNoCertificado = xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("noCertificadoSAT").Value
                    strCadenaOriginal = GeneraCadenaOriginalTimbrado(xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).OuterXml)
                    strMotivo = ValidaSelloDigital(strSello, strCertificado, strCadenaOriginal, strNoCertificado)

                    If strMotivo = "Sello con digestión SHA1" Then
                        If xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_timbrado).Attributes("FechaTimbrado").Value >= "2011-01-01" Then
                            strEstado = "Válido"
                            strEstadoId = "1"
                        Else
                            strEstado = "Inválido"
                            strEstadoId = "2"
                            strMotivo += String.Format(", fecha del timbrado comprobante '{0}'. El año del comprobante debe ser a partir del 2011 para la digestion SHA1", xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("TimbreFiscalDigital", ns_cfdi).Attributes("FechaTimbrado").Value)
                        End If
                    ElseIf strMotivo = "Sello con digestión MD5" Then
                        strEstado = "Inválido"
                        strEstadoId = "2"
                        strMotivo += "La digestión del sello SAT (Timbrado) MD5 es inválida, se requiere una digestión SHA1"
                    End If
                Else
                    strEstado = "Inválido"
                    strEstadoId = "2"
                End If
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida Encriptación del sello SAT (Timbrado)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida el tipo encriptación del Sello SAT"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception

            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida Encriptación del sello SAT (Timbrado)"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida el tipo encriptación del Sello SAT"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = "Error al desencriptar el sello digital " + ex.Message()
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleValidaSat.AppendChild(elem)
        End Try
    End Sub

    Private Sub VerirficaFileSize(ByVal _archivo As String)
        Try
            Dim MyFile As New FileInfo(_archivo)
            Dim FileSize As Long = MyFile.Length

            If FileSize <= 0 Then
                MyFile.Delete()
            End If
        Catch ex As Exception
            'Se ignora
        End Try
    End Sub

    Private Sub Total_ValidacionesSAT()
        Dim intNoValidacionesSAT As Integer
        Dim estado As String = ""
        Dim estadoId As Int16 = 0

        Try
            intNoValidacionesSAT = eleValidaSat.ChildNodes.Count
            intNoValidosSAT = eleValidaSat.SelectNodes("Validacion[@EstadoId=1]").Count
            intNoInvalidosSAT = eleValidaSat.SelectNodes("Validacion[@EstadoId=2]").Count
            intNoAlertasSAT = eleValidaSat.SelectNodes("Validacion[@EstadoId=3]").Count

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("NoValidaciones")
            att.Value = intNoValidacionesSAT
            eleValidaSat.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoValidos")
            att.Value = intNoValidosSAT
            eleValidaSat.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoInvalidos")
            att.Value = intNoInvalidosSAT
            eleValidaSat.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoAlertas")
            att.Value = intNoAlertasSAT
            eleValidaSat.Attributes.Append(att)

            If intNoInvalidosSAT > 0 Then
                estadoId = 2
                estado = "Inválido"
            ElseIf intNoAlertasSAT > 0 Then
                estadoId = 3
                estado = "Válido con (" & intNoAlertasSAT & ") alertas"
            Else
                estadoId = 1
                estado = "Válido"
            End If

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = estadoId
            eleValidaSat.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = estado
            eleValidaSat.Attributes.Append(att)

            'If intNoInvalidosSAT > 0 Then
            '    att = xmlDoc.CreateAttribute("Error")
            '    att.Value = "True"
            '    eleValidaSat.Attributes.Append(att)
            'End If

        Catch ex As Exception
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            eleValidaSat.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message
            eleValidaSat.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            eleValidaSat.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            eleValidaSat.Attributes.Append(att)
        End Try
    End Sub

    Private Function ObtieneCertificadosValidos(ByVal RFC As String)
        Dim dtCertificados As New DataTable
        Dim strCertificados As String = ""
        Dim strResult As String = ""

        Try
            dtCertificados = dtExecuteQuery("spGetCertificadosValidos_RFC", New Object() {RFC}, strConnection)

            If dtCertificados.Rows.Count > 0 Then
                For Each Row As DataRow In dtCertificados.Rows
                    strCertificados += String.Format("{0}, ", Row.Item("no_serie"))
                Next
            End If

            If strCertificados.Length > 0 Then
                strResult = String.Format("Certificados Válidos ({0}): {1}", dtCertificados.Rows.Count, strCertificados.Substring(0, strCertificados.Length - 2))
            End If

            Return strResult

        Catch ex As Exception
            Throw ex
        End Try
    End Function

#End Region


#Region "Validacion de Estructura"

    Private Sub validaciones_Estructura()
        Valida_Esquema()
        TotalValidacionesEstructura()
    End Sub

    Private Sub Valida_Esquema()
        Dim xmlTrimed As XmlDocument

        Try
            xmlTrimed = XMLDocumentTrim(xmlDoc, 3)
            Dim tr As New XmlTextReader(New StringReader(xmlTrimed.OuterXml))
            Dim vr As New XmlValidatingReader(tr)
            Dim strElement As String = ""

            vr.Schemas.Add(ns_cfdi, ConfigurationManager.AppSettings("CfdV3"))
            vr.Schemas.Add("http://www.sat.gob.mx/implocal", ConfigurationManager.AppSettings("impLocal"))
            vr.Schemas.Add("http://www.sat.gob.mx/donat", ConfigurationManager.AppSettings("donatarias"))
            vr.Schemas.Add("http://www.sat.gob.mx/terceros", ConfigurationManager.AppSettings("terceros"))
            vr.Schemas.Add("http://www.sat.gob.mx/psgecfd", ConfigurationManager.AppSettings("psgecfd"))
            vr.Schemas.Add("http://www.sat.gob.mx/divisas", ConfigurationManager.AppSettings("divisas"))
            vr.Schemas.Add("http://www.sat.gob.mx/ecb", ConfigurationManager.AppSettings("ecb"))
            vr.Schemas.Add("http://www.sat.gob.mx/ecc", ConfigurationManager.AppSettings("ecc"))
            vr.Schemas.Add("http://www.sat.gob.mx/detallista", ConfigurationManager.AppSettings("detallista"))
            vr.Schemas.Add("http://www.sat.gob.mx/ventavehiculos", ConfigurationManager.AppSettings("vehiculos"))
            vr.Schemas.Add("http://www.sat.gob.mx/pfic", ConfigurationManager.AppSettings("pfic"))
            vr.Schemas.Add("http://www.sat.gob.mx/TuristaPasajeroExtranjero", ConfigurationManager.AppSettings("turista"))
            vr.Schemas.Add("http://www.sat.gob.mx/leyendasFiscales", ConfigurationManager.AppSettings("leyendas"))
            vr.Schemas.Add("http://www.sat.gob.mx/psgcfdsp", ConfigurationManager.AppSettings("psgcfdsp"))
            vr.Schemas.Add("http://www.sat.gob.mx/iedu", ConfigurationManager.AppSettings("iedu"))
            vr.Schemas.Add("http://www.sat.gob.mx/TimbreFiscalDigital", ConfigurationManager.AppSettings("TimbreFiscal"))
            vr.ValidationType = ValidationType.Schema

            AddHandler vr.ValidationEventHandler, AddressOf ValidationHandler
            While vr.Read()
                strElement = vr.LocalName
                If vr.NamespaceURI = ns_cfdi Then
                    flgAddenda = False
                Else
                    flgAddenda = True
                End If

                If vr.NodeType = XmlNodeType.Element Then
                    While vr.MoveToNextAttribute()
                        PrintTypeInfo(vr, strElement)
                    End While
                End If

            End While

        Catch ex As Exception
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("MotivoError")
            att.Value = ex.Message()
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            eleValidaEstructura.Attributes.Append(att)

        End Try
    End Sub

    Private Sub ValidationHandler(ByVal sender As Object, ByVal args As ValidationEventArgs)
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim strEstado As String = ""
        Dim intEstadoId As Integer = 0

        Try
            If sender IsNot Nothing Then
                If flgAddenda Then
                    strEstado = "Alerta"
                    intEstadoId = 3
                Else
                    If args.Severity = XmlSeverityType.Error Then
                        strEstado = "Inválido"
                        intEstadoId = 2
                    ElseIf args.Severity = XmlSeverityType.Warning Then
                        strEstado = "Alerta"
                        intEstadoId = 3
                    End If
                End If


                Dim att As XmlNode
                att = xmlDoc.CreateAttribute("Nombre")
                att.Value = sender.name
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Descripcion")
                att.Value = "Valida la estructura del xml"
                elem.Attributes.Append(att)

                If intEstadoId <> 2 Then
                    att = xmlDoc.CreateAttribute("Error")
                    att.Value = "False"
                    elem.Attributes.Append(att)
                Else
                    att = xmlDoc.CreateAttribute("Error")
                    att.Value = "True"
                    elem.Attributes.Append(att)
                End If

                att = xmlDoc.CreateAttribute("Motivo")
                att.Value = args.Message
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Estado")
                att.Value = strEstado
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("EstadoId")
                att.Value = intEstadoId
                elem.Attributes.Append(att)
            Else
                Dim att As XmlNode
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Motivo")
                att.Value = "Attibuto a validar vacío."
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Estado")
                att.Value = "Inválido"
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("EstadoId")
                att.Value = "2"
                elem.Attributes.Append(att)
            End If

        Catch ex As Exception
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message()
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleValidaEstructura.AppendChild(elem)
        End Try
    End Sub

    Private Sub PrintTypeInfo(ByVal vr As XmlValidatingReader, ByVal strElement As String)
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim IsValidacion As Boolean = False

        Try
            If Not (vr.SchemaType Is Nothing) Then
                If TypeOf vr.SchemaType Is XmlSchemaDatatype Or TypeOf vr.SchemaType Is XmlSchemaSimpleType Then
                    Dim value As Object = vr.ReadTypedValue()
                    If value IsNot Nothing Then
                        If Not strElement = "Concepto" Then
                            IsValidacion = True
                            Dim att As XmlNode
                            att = xmlDoc.CreateAttribute("Nombre")
                            att.Value = String.Format("Validación de '{1}' en {0}", strElement, vr.Name)
                            elem.Attributes.Append(att)

                            att = xmlDoc.CreateAttribute("Descripcion")
                            att.Value = "Valida la estructura del xml"
                            elem.Attributes.Append(att)

                            att = xmlDoc.CreateAttribute("Motivo")
                            att.Value = vr.Value
                            elem.Attributes.Append(att)

                            att = xmlDoc.CreateAttribute("Estado")
                            att.Value = "Válido"
                            elem.Attributes.Append(att)

                            att = xmlDoc.CreateAttribute("EstadoId")
                            att.Value = "1"
                            elem.Attributes.Append(att)
                        End If
                    End If
                Else
                    If TypeOf vr.SchemaType Is XmlSchemaComplexType Then
                        Dim sct As XmlSchemaComplexType = CType(vr.SchemaType, XmlSchemaComplexType)
                        IsValidacion = True
                        Dim att As XmlNode
                        att = xmlDoc.CreateAttribute("Nombre")
                        att.Value = vr.Name
                        elem.Attributes.Append(att)

                        att = xmlDoc.CreateAttribute("Descripcion")
                        att.Value = "Valida la estructura del xml"
                        elem.Attributes.Append(att)

                        att = xmlDoc.CreateAttribute("Motivo")
                        att.Value = ""
                        elem.Attributes.Append(att)

                        att = xmlDoc.CreateAttribute("Estado")
                        att.Value = "Válido"
                        elem.Attributes.Append(att)

                        att = xmlDoc.CreateAttribute("EstadoId")
                        att.Value = "1"
                        elem.Attributes.Append(att)
                    End If
                End If
            End If

        Catch ex As Exception
            IsValidacion = True
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message()
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            If IsValidacion Then eleValidaEstructura.AppendChild(elem)
        End Try
    End Sub

    Private Sub TotalValidacionesEstructura()
        Dim intNoValidacionesEstructura As Integer
        Dim estado As String = ""
        Dim estadoID As Int16 = 0

        Try
            intNoValidacionesEstructura = eleValidaEstructura.ChildNodes.Count + GetNumberOfAttributes(xmlDoc)
            intNoValidosEstructura = eleValidaEstructura.SelectNodes("Validacion[@EstadoId=1]").Count
            intNoInvalidosEstructura = eleValidaEstructura.SelectNodes("Validacion[@EstadoId=2]").Count
            intNoAlertasEstructura = eleValidaEstructura.SelectNodes("Validacion[@EstadoId=3]").Count

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("NoValidaciones")
            att.Value = intNoValidacionesEstructura
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoValidos")
            att.Value = intNoValidosEstructura
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoInvalidos")
            att.Value = intNoInvalidosEstructura
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoAlertas")
            att.Value = intNoAlertasEstructura
            eleValidaEstructura.Attributes.Append(att)

            If intNoInvalidosEstructura > 0 Then
                estadoID = 2
                estado = "Inválido"
            ElseIf intNoAlertasEstructura > 0 Then
                estadoID = 3
                estado = "Válido con (" & intNoAlertasEstructura & ") alertas"
            Else
                estadoID = 1
                estado = "Válido"
            End If

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = estadoID
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = estado
            eleValidaEstructura.Attributes.Append(att)

            'If intNoInvalidosEstructura > 0 Then
            '    att = xmlDoc.CreateAttribute("Error")
            '    att.Value = "True"
            '    eleValidaEstructura.Attributes.Append(att)
            'End If

        Catch ex As Exception
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("MotivoError")
            att.Value = ex.Message()
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            eleValidaEstructura.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            eleValidaEstructura.Attributes.Append(att)
        End Try
    End Sub

    Private Function GetNumberOfAttributes(ByVal xmlDoc As XmlDocument) As Int64
        Try
            Return AttInNode(xmlDoc("Comprobante"))
        Catch ex As Exception
            Return 0
        End Try
    End Function

    Private Function AttInNode(ByVal _nodo As XmlNode) As Int64
        Dim _noAtts As Int64 = 0
        If _nodo.HasChildNodes Then
            For Each _nodoChild As XmlNode In _nodo.ChildNodes
                _noAtts += AttInNode(_nodoChild)
            Next
        End If
        _noAtts += _nodo.Attributes.Count
        Return _noAtts
    End Function

#End Region

#Region "Validacion de Contenido"

    Public Sub Validaciones_Contenido()
        Valida_CodigoPostal()
        Valida_ImportesConceptos()
        Valida_Impuestos()
        ValidaModificacionContenido()
        ValidaEspaciosEnAtributos()
        TotalValidacionesContenido()
    End Sub

    Private Sub Valida_CodigoPostal()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim strCodigoPostal As String = ""
        Dim strColonia As String = ""
        Dim strMunicipio As String = ""
        Dim strEdo As String = ""
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim bolValidaCP As Boolean = True
        Dim connectObj As SqlConnection
        Dim commandObj As SqlCommand
        Dim resultado As Boolean = False

        Try
            ''SE VALIDA QUE EXISTAN LOS ATRIBUTOS REQUERIDOS
            ''SI NO EXISTE ALGUNO DE LOS ATRIBUTOS, LA VALIDACION SE MARCA COMO INVALIDA
            '===========================================================================

            If xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Item("DomicilioFiscal", ns_cfdi).Attributes("codigoPostal") IsNot Nothing Then
                If xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Item("DomicilioFiscal", ns_cfdi).Attributes("codigoPostal").Value = "" Then
                    strMotivo = "El atributo codigoPostal no puede tener un valor de vacio."
                    strEstado = "Inválido"
                    strEstadoId = "2"
                    bolValidaCP = False
                End If
            End If

            If bolValidaCP Then
                strCodigoPostal = xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Item("DomicilioFiscal", ns_cfdi).Attributes("codigoPostal").Value
                'strColonia = xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Item("DomicilioFiscal", ns_cfdi).Attributes("colonia").Value
                'strMunicipio = xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Item("DomicilioFiscal", ns_cfdi).Attributes("municipio").Value
                'strEdo = xmlDoc("Comprobante", ns_cfdi).Item("Emisor", ns_cfdi).Item("DomicilioFiscal", ns_cfdi).Attributes("estado").Value

                'connectObj = New SqlConnection(strConnection)
                'connectObj.Open()
                'commandObj = New SqlCommand("spValidaCP", connectObj)
                'commandObj.CommandType = CommandType.StoredProcedure
                'commandObj.Parameters.Add("@CodigoPostal", SqlDbType.VarChar).Value = strCodigoPostal
                'commandObj.Parameters.Add("@Colonia", SqlDbType.VarChar).Value = strColonia
                'commandObj.Parameters.Add("@Municipio", SqlDbType.VarChar).Value = strMunicipio
                'commandObj.Parameters.Add("@Estado", SqlDbType.VarChar).Value = strEdo
                'resultado = commandObj.ExecuteScalar()
                'connectObj.Close()

                If IsNumeric(strCodigoPostal) Then
                    strEstado = "Válido"
                    strMotivo = "El código postal es válido."
                    strEstadoId = "1"
                Else
                    strEstado = "Inválido"
                    strMotivo = "El código postal es inválido."
                    strEstadoId = "2"
                    'strMotivo = "No se encontró el código postal " & strCodigoPostal & " con colonia " & strColonia & _
                    '            ", municipio " & strMunicipio & " y estado " & strEdo

                    'strEstado = "Alerta"
                    'strEstadoId = "3"
                End If
            End If

            'If Not strEstadoId = EstadoId.Valido Then
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida Código Postal"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el código postal se encuentre registrado en el Servicio Postal Mexicano"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)
            'End If
        Catch ex As Exception
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message()
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            If connectObj IsNot Nothing Then connectObj.Dispose()
            eleContenido.AppendChild(elem)
        End Try
    End Sub

    Private Sub Valida_ImportesConceptos()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim att As XmlNode
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim decTotalConceptos As Decimal = 0
        Try
            If xmlDoc("Comprobante", ns_cfdi).Item("Conceptos", ns_cfdi) Is Nothing Then
                elem = xmlDoc.CreateElement("Validacion")
                strMotivo = "El comprobante no tiene nodo conceptos"
                strEstado = "Inválido"
                strEstadoId = "2"

                att = xmlDoc.CreateAttribute("Nombre")
                att.Value = "Valida Importe de Conceptos"
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Descripcion")
                att.Value = "Valida los importes de los conceptos del comprobante"
                elem.Attributes.Append(att)

                If strEstadoId <> "2" Then
                    att = xmlDoc.CreateAttribute("Error")
                    att.Value = "False"
                    elem.Attributes.Append(att)
                Else
                    att = xmlDoc.CreateAttribute("Error")
                    att.Value = "True"
                    elem.Attributes.Append(att)
                End If

                att = xmlDoc.CreateAttribute("Motivo")
                att.Value = strMotivo
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Estado")
                att.Value = strEstado
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("EstadoId")
                att.Value = strEstadoId
                elem.Attributes.Append(att)
                eleContenido.AppendChild(elem)

            ElseIf xmlDoc("Comprobante", ns_cfdi).Item("Conceptos", ns_cfdi).Item("Concepto", ns_cfdi) Is Nothing Then
                elem = xmlDoc.CreateElement("Validacion")
                strMotivo = "El comprobante no tiene nodo concepto"
                strEstado = "Inválido"
                strEstadoId = "2"

                att = xmlDoc.CreateAttribute("Nombre")
                att.Value = "Valida Importe de Conceptos"
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Descripcion")
                att.Value = "Valida los importes de los conceptos del comprobante"
                elem.Attributes.Append(att)

                If strEstadoId <> "2" Then
                    att = xmlDoc.CreateAttribute("Error")
                    att.Value = "False"
                    elem.Attributes.Append(att)
                Else
                    att = xmlDoc.CreateAttribute("Error")
                    att.Value = "True"
                    elem.Attributes.Append(att)
                End If

                att = xmlDoc.CreateAttribute("Motivo")
                att.Value = strMotivo
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("Estado")
                att.Value = strEstado
                elem.Attributes.Append(att)

                att = xmlDoc.CreateAttribute("EstadoId")
                att.Value = strEstadoId
                elem.Attributes.Append(att)
                eleContenido.AppendChild(elem)
            Else
                For Each eleConcepto As XmlElement In xmlDoc("Comprobante", ns_cfdi).Item("Conceptos", ns_cfdi).ChildNodes
                    elem = xmlDoc.CreateElement("Validacion")
                    ''VALIDA CANTIDAD VS PRECIO UNITARIO
                    '===================================
                    Dim decCantidad As Decimal = eleConcepto.Attributes("cantidad").Value
                    Dim decValorUnitario As Decimal = eleConcepto.Attributes("valorUnitario").Value
                    Dim decImporte As Decimal = eleConcepto.Attributes("importe").Value
                    Dim strDescripcion As String = eleConcepto.Attributes("descripcion").Value

                    If (decCantidad * decValorUnitario) <> decImporte Then
                        If (decImporte - (decCantidad * decValorUnitario)) >= 1.0 OrElse (decImporte - (decCantidad * decValorUnitario)) <= -1.0 Then
                            strMotivo = String.Format("En el concepto '{0}', el valor del atributo importe no coincide con la cantidad y el valor unitario", strDescripcion.Trim)
                            strEstado = "Inválido"
                            strEstadoId = "2"
                        Else
                            strMotivo = String.Format("En el concepto '{0}', el valor del atributo importe no coincide con la cantidad y el valor unitario", strDescripcion.Trim)
                            strEstado = "Alerta"
                            strEstadoId = "3"
                        End If
                    Else
                        strMotivo = String.Format("El importe del concepto '{0}', es válido.", strDescripcion.Trim)
                        strEstado = "Válido"
                        strEstadoId = "1"
                    End If

                    decTotalConceptos += decImporte

                    att = xmlDoc.CreateAttribute("Nombre")
                    att.Value = "Valida Importe de Conceptos"
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("Descripcion")
                    att.Value = "Valida que el importe del concepto coincida con la cantidad y el valor unitario"
                    elem.Attributes.Append(att)

                    If strEstadoId <> "2" Then
                        att = xmlDoc.CreateAttribute("Error")
                        att.Value = "False"
                        elem.Attributes.Append(att)
                    Else
                        att = xmlDoc.CreateAttribute("Error")
                        att.Value = "True"
                        elem.Attributes.Append(att)
                    End If

                    att = xmlDoc.CreateAttribute("Motivo")
                    att.Value = strMotivo
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("Estado")
                    att.Value = strEstado
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("EstadoId")
                    att.Value = strEstadoId
                    elem.Attributes.Append(att)
                    eleContenido.AppendChild(elem)
                Next
            End If


            ''EN CASO DE QUE LOS IMPORTES SE ENCUENTREN CORRECTOS
            ''SE PROCEDE A VALIDAR EL TOTAL DE LOS IMPORTES VS SUBTOTAL
            '==========================================================
            If (decTotalConceptos - xmlDoc("Comprobante", ns_cfdi).Attributes("subTotal").Value) = 0 Then
                strEstado = "Válido"
                strEstadoId = "1"
                strMotivo = String.Format("Total de importes validados '{0}'", decTotalConceptos)
            ElseIf (decTotalConceptos - xmlDoc("Comprobante", ns_cfdi).Attributes("subTotal").Value) <= 1 AndAlso _
               (decTotalConceptos - xmlDoc("Comprobante", ns_cfdi).Attributes("subTotal").Value) >= -1 Then
                strEstado = "Alerta"
                strEstadoId = "3"
                strMotivo = String.Format("Total de importes validados '{0}'", decTotalConceptos)
            Else
                strMotivo = "El total de los importes de los conceptos no coincide con el sub total del comprobante"
                strEstado = "Inválido"
                strEstadoId = "2"
            End If

            elem = xmlDoc.CreateElement("Validacion")

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida Importe Conceptos - subTotal"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el total de los importes que existen en los conceptos, sea igual que el sub total"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)
            eleContenido.AppendChild(elem)

        Catch ex As Exception

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message()
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
            eleContenido.AppendChild(elem)
        End Try
    End Sub

    Private Sub Valida_Impuestos()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim decSumaTraslados As Decimal = 0
        Dim decSumaRetenciones As Decimal = 0
        Dim decSubTotal As Decimal = 0
        Dim decTotal As Decimal = 0
        Dim decDescuento As Decimal = 0

        Try
            '' SI EL COMPROBANTE NO TIENE EL NODO IMPUESTOS, LA VALIDACIÓN SE MARCA COMO INVALIDA
            '' ==================================================================================
            If xmlDoc("Comprobante", ns_cfdi).Item("Impuestos", ns_cfdi) Is Nothing Then
                strMotivo = "Comprobante no tiene nodo Impuestos"
                strEstado = "Inválido"
                strEstadoId = "2"
            Else
                '' SI EL COMPROBANTE CONTIENE TRASLADOS, SE PROCEDE A SUMAR LOS IMPORTES DE LOS TRASLADOS
                '' ======================================================================================
                If xmlDoc("Comprobante", ns_cfdi).Item("Impuestos", ns_cfdi).Item("Traslados", ns_cfdi) IsNot Nothing Then
                    For Each eleTraslado As XmlElement In xmlDoc("Comprobante", ns_cfdi).Item("Impuestos", ns_cfdi).Item("Traslados", ns_cfdi).ChildNodes
                        decSumaTraslados += eleTraslado.Attributes("importe").Value
                    Next
                End If

                '' SI EL COMPROBANTE CONTIENE RETENCIONES, SE PROCEDE A SUMAR LOS IMPORTES DE LAS RETENCIONES
                '' ==========================================================================================
                If xmlDoc("Comprobante", ns_cfdi).Item("Impuestos", ns_cfdi).Item("Retenciones", ns_cfdi) IsNot Nothing Then
                    For Each eleRetencion As XmlElement In xmlDoc("Comprobante", ns_cfdi).Item("Impuestos", ns_cfdi).Item("Retenciones", ns_cfdi).ChildNodes
                        decSumaRetenciones += eleRetencion.Attributes("importe").Value
                    Next
                End If

            End If

            '' SI EL COMPROBANTE TIENE COMPLEMENTO, SE PROCEDE A SUMAR LOS IMPORTES
            '' ====================================================================
            If xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi) IsNot Nothing Then
                If xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("ImpuestosLocales", "http://www.sat.gob.mx/implocal") IsNot Nothing Then
                    For Each eleImpLocal As XmlElement In xmlDoc("Comprobante", ns_cfdi).Item("Complemento", ns_cfdi).Item("ImpuestosLocales", "http://www.sat.gob.mx/implocal").ChildNodes
                        If eleImpLocal.LocalName = "TrasladosLocales" Then
                            decSumaTraslados += eleImpLocal.Attributes("Importe").Value
                        ElseIf eleImpLocal.LocalName = "RetencionesLocales" Then
                            decSumaRetenciones += eleImpLocal.Attributes("Importe").Value
                        End If
                    Next
                End If
            End If

            If xmlDoc("Comprobante", ns_cfdi).Attributes("descuento") IsNot Nothing Then
                decDescuento = xmlDoc("Comprobante", ns_cfdi).Attributes("descuento").Value
            End If

            decSubTotal = xmlDoc("Comprobante", ns_cfdi).Attributes("subTotal").Value
            decTotal = xmlDoc("Comprobante", ns_cfdi).Attributes("total").Value

            If (decTotal - (decSubTotal + decSumaTraslados - decSumaRetenciones - decDescuento)) = 0 Then
                strEstado = "Válido"
                strMotivo = String.Format("Total importes y sub total validados '{0}'", decTotal)
                strEstadoId = "1"
            ElseIf (decTotal - (decSubTotal + decSumaTraslados - decSumaRetenciones - decDescuento)) <= 1 AndAlso _
                           (decTotal - (decSubTotal + decSumaTraslados - decSumaRetenciones - decDescuento)) >= -1 Then
                strEstado = "Alerta"
                strMotivo = String.Format("Total importes y sub total validados '{0}'", decTotal)
                strEstadoId = "3"
            Else
                strMotivo = "La suma del subTotal, Traslados y Retenciones, no coinciden con el total del comprobante"
                strEstado = "Invalido"
                strEstadoId = "2"
            End If
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida Impuestos"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que la suma de los impuestos y subTotal coincida con el total"
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message()
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleContenido.AppendChild(elem)
        End Try
    End Sub

    Public Sub ValidaModificacionContenido()
        Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")
        Dim strMotivo As String = ""
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Try
            If xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã¡") > 0 OrElse xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã©") > 0 OrElse _
            xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã*") > 0 OrElse xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã³") > 0 OrElse _
            xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ãº") > 0 OrElse xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã") > 0 OrElse _
            xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã" & Chr(147)) > 0 OrElse xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ãš") > 0 OrElse _
            xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã±") > 0 OrElse xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Ã'") > 0 OrElse _
            xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Âº") > 0 OrElse xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Âª") > 0 OrElse _
            xmlDoc("Comprobante", ns_cfdi).InnerXml.IndexOf("Â¿") > 0 Then
                strMotivo = "El contenido del comprobante fué modificado por un cliente de correo electrónico durante el envío. Favor de verificar modificaciones en caracteres especiales y caracteres con acento."
                strEstado = "Inválido"
                strEstadoId = "2"
            Else
                strMotivo = "El contenido del comprobante no ha sido modificado."
                strEstado = "Válido"
                strEstadoId = "1"
            End If

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida modificaciones en el contenido del comprobante"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el contenido del comprobante no haya sido modificado debido a su envío por correo electrónico."
            elem.Attributes.Append(att)

            If strEstadoId <> "2" Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "False"
                elem.Attributes.Append(att)
            Else
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                elem.Attributes.Append(att)
            End If

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = strMotivo
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = strEstado
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = strEstadoId
            elem.Attributes.Append(att)

        Catch ex As Exception
            Dim att As XmlNode

            att = xmlDoc.CreateAttribute("Nombre")
            att.Value = "Valida modificaciones en el contenido del comprobante"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Descripcion")
            att.Value = "Valida que el contenido del comprobante no haya sido modificado debido a su envío por correo electrónico."
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Motivo")
            att.Value = ex.Message()
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            elem.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            elem.Attributes.Append(att)
        Finally
            eleContenido.AppendChild(elem)
        End Try

    End Sub

    Private Sub ValidaEspaciosEnAtributos()
        ValidaNodos(xmlDoc("Comprobante", ns_cfdi))
    End Sub

    Private Sub ValidaNodos(ByVal _elemento As XmlElement)
        Try
            For Each elem As XmlElement In _elemento.ChildNodes
                ValidaNodos(elem)
            Next

            For Each atributo As XmlAttribute In _elemento.Attributes
                If Len(atributo.Value) <> Len(atributo.Value.ToString.Trim) Then
                    Dim att As XmlNode
                    Dim elem As XmlElement = xmlDoc.CreateElement("Validacion")

                    att = xmlDoc.CreateAttribute("Nombre")
                    att.Value = "Valida espacios en blanco"
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("Descripcion")
                    att.Value = "Valida que los atributos no contengan espacios en blanco al inicio o al final de la cadena"
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("Error")
                    att.Value = "False"
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("Motivo")
                    att.Value = "Se encontró un espacio en blanco ' ' al final del atributo '" & atributo.Name & "'"
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("Estado")
                    att.Value = "Alerta"
                    elem.Attributes.Append(att)

                    att = xmlDoc.CreateAttribute("EstadoId")
                    att.Value = "3"
                    elem.Attributes.Append(att)

                    eleContenido.AppendChild(elem)
                End If
            Next
        Catch ex As Exception

        End Try
    End Sub

    Private Sub TotalValidacionesContenido()
        Dim intNoValidacionesContenido As Integer
        Dim estado As String = ""
        Dim estadoID As Int16 = 0
        Try
            intNoValidacionesContenido = eleContenido.ChildNodes.Count
            intNoValidosContenido = eleContenido.SelectNodes("Validacion[@EstadoId=1]").Count
            intNoInvalidosContenido = eleContenido.SelectNodes("Validacion[@EstadoId=2]").Count
            intNoAlertasContenido = eleContenido.SelectNodes("Validacion[@EstadoId=3]").Count

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("NoValidaciones")
            att.Value = intNoValidacionesContenido
            eleContenido.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoValidos")
            att.Value = intNoValidosContenido
            eleContenido.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoInvalidos")
            att.Value = intNoInvalidosContenido
            eleContenido.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoAlertas")
            att.Value = intNoAlertasContenido
            eleContenido.Attributes.Append(att)

            If intNoInvalidosContenido > 0 Then
                estadoID = 2
                estado = "Inválido"
            ElseIf intNoAlertasContenido > 0 Then
                estadoID = 3
                estado = "Válido con (" & intNoAlertasContenido & ") alertas"
            Else
                estadoID = 1
                estado = "Válido"
            End If

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = estadoID
            eleContenido.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = estado
            eleContenido.Attributes.Append(att)

            'If intNoInvalidoscontenido > 0 Then
            '    att = xmlDoc.CreateAttribute("Error")
            '    att.Value = "True"
            '    eleContenido.Attributes.Append(att)
            'End If

        Catch ex As Exception
            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            eleContenido.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("MotivoError")
            att.Value = ex.Message()
            eleContenido.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            eleContenido.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            eleContenido.Attributes.Append(att)
        End Try
    End Sub

#End Region

    Private Sub Total_ValidacionesResultado()
        Dim intNovalidaciones As Integer = 0
        Dim intValidas As Integer = 0
        Dim intInvalidas As Integer = 0
        Dim intAlertas As Integer = 0
        Dim IntNoErrores As Integer = 0
        Dim estado As String = ""
        Dim estadoID As Int16 = 0

        Try
            intNovalidaciones = eleResultado.SelectNodes("Validaciones/Validacion").Count + GetNumberOfAttributes(xmlDoc)
            intInvalidas = eleResultado.SelectNodes("Validaciones/Validacion[@EstadoId=2]").Count
            intAlertas = eleResultado.SelectNodes("Validaciones/Validacion[@EstadoId=3]").Count
            intValidas = intNovalidaciones - intInvalidas - intAlertas

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("NoValidaciones")
            att.Value = intNovalidaciones
            eleResultado.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoValidos")
            att.Value = intValidas
            eleResultado.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoInvalidos")
            att.Value = intInvalidas
            eleResultado.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("NoAlertas")
            att.Value = intAlertas
            eleResultado.Attributes.Append(att)

            If intInvalidas > 0 Then
                estadoID = 2
                estado = "Inválido"
            ElseIf intAlertas > 0 Then
                estadoID = 3
                estado = "Válido con (" & intAlertas & ") alertas"
            Else
                estadoID = 1
                estado = "Válido"
            End If

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = estadoID
            eleResultado.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = estado
            eleResultado.Attributes.Append(att)

            IntNoErrores = eleResultado.SelectNodes("Validaciones[@Error='True']").Count
            If IntNoErrores > 0 Then
                att = xmlDoc.CreateAttribute("Error")
                att.Value = "True"
                eleResultado.Attributes.Append(att)
            End If

        Catch ex As Exception

            Dim att As XmlNode
            att = xmlDoc.CreateAttribute("Error")
            att.Value = "True"
            eleResultado.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("MotivoError")
            att.Value = ex.Message()
            eleResultado.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("Estado")
            att.Value = "Inválido"
            eleResultado.Attributes.Append(att)

            att = xmlDoc.CreateAttribute("EstadoId")
            att.Value = "2"
            eleResultado.Attributes.Append(att)

        End Try
    End Sub

    Private Sub LimpiaVariables()
        eleResultado = Nothing
        eleValidaEstructura = Nothing
        eleValidaSat = Nothing
        intNoValidosSAT = 0
        intNoInvalidosSAT = 0
        intNoAlertasSAT = 0
        intNoValidosEstructura = 0
        intNoInvalidosEstructura = 0
        intNoAlertasEstructura = 0
    End Sub

End Class
