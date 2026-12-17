Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports System.ComponentModel
Imports System.Xml
Imports System.Threading
Imports System.Globalization
Imports System.Data.SqlClient

<System.Web.Services.WebService(Namespace:="http://tempuri.org/")> _
<System.Web.Services.WebServiceBinding(ConformsTo:=WsiProfiles.BasicProfile1_1)> _
<ToolboxItem(False)> _
Public Class servicioValidacion
    Inherits System.Web.Services.WebService

    <WebMethod(Description:="Valida un comprobante CFDI")> _
    Public Function ValidarFactura(ByVal Factura As String, ByVal version As Decimal, ByVal AccountCode As String) As String
        Dim strResultado As String = ""
        Dim xmlDoc As New XmlDocument
        Dim _version As Decimal
        Dim rfcEmisor As String = ""
        Dim rfcReceptor As String = ""
        Dim fechaFactura As String = ""
        Dim _tipoComprobante As String = ""
        'Dim FacturaLimpia As String = ""

        'FacturaLimpia = removerNull(Factura)

        Try
            Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")

            Try
                xmlDoc.PreserveWhitespace = True
                xmlDoc.LoadXml(Factura)
                _version = CLASES.FUNCIONES.GetVersion(xmlDoc)
                _tipoComprobante = CLASES.FUNCIONES.GetTipoComprobante(xmlDoc, _version)
            Catch ex As Exception
                xmlDoc = Nothing
            End Try


            If xmlDoc Is Nothing Then
                strResultado = CLASES.FUNCIONES.XMLError("El comprobante proporcionado no cumple con el estándar de un documento xml.")
            ElseIf AccountCode.Trim = "" OrElse Not CLASES.FUNCIONES.EsGuid(AccountCode) Then
                strResultado = CLASES.FUNCIONES.XMLError("El AccountCode proporcionado no pertenece a una licencia válida.")
            ElseIf CLASES.FUNCIONES.ValidaLicencia(xmlDoc, _version, AccountCode, rfcEmisor, rfcReceptor, fechaFactura) = False Then
                strResultado = CLASES.FUNCIONES.XMLError("El AccountCode proporcionado es inválido o ha expirado. Verifique que el R.F.C. se encuentre bien escrito o que sea un R.F.C. permitido.")
            Else

                strResultado = validador.IdentificaTipoComprobante(xmlDoc, _version, Server.MapPath("~\CER"), True, True, _tipoComprobante.ToUpper)
                strResultado = ConvierteANuevaVersion(strResultado, Factura)

                Try
                    'activar para produccion
                    InsertaRegistro(rfcEmisor, rfcReceptor, AccountCode, fechaFactura)
                Catch ex As Exception
                End Try

                Try
                    'activar para produccion
                    InsertaResultado(rfcEmisor, rfcReceptor, AccountCode, fechaFactura, strResultado)
                Catch ex As Exception
                End Try

            End If

        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: validaComprobante", ex)
            strResultado = CLASES.FUNCIONES.XMLError("Ocurrió una excepción al validar el comprobante. #001")
        Finally
            xmlDoc = Nothing
            _version = Nothing
            rfcEmisor = Nothing
            rfcReceptor = Nothing
            fechaFactura = Nothing
            _tipoComprobante = Nothing
        End Try

        Return strResultado
    End Function

    '<WebMethod(Description:="Valida un comprobante CFD o CFDI")> _
    'Public Function PreValidarFactura(ByVal Factura As String, ByVal version As Decimal, ByVal AccountCode As String) As String
    '    Dim strResultado As String = ""
    '    Dim xmlDoc As New XmlDocument
    '    Dim _version As Decimal
    '    Dim rfcEmisor As String = ""
    '    Dim rfcReceptor As String = ""
    '    Dim fechaFactura As String = ""

    '    Try
    '        Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")

    '        Try
    '            xmlDoc.PreserveWhitespace = True
    '            xmlDoc.LoadXml(Factura)
    '            _version = CLASES.FUNCIONES.GetVersion(xmlDoc)
    '        Catch ex As Exception
    '            xmlDoc = Nothing
    '        End Try


    '        If xmlDoc Is Nothing Then
    '            strResultado = CLASES.FUNCIONES.XMLError("El comprobante proporcionado no cumple con el estándar de un documento xml.")
    '        ElseIf AccountCode.Trim = "" OrElse Not CLASES.FUNCIONES.EsGuid(AccountCode) Then
    '            strResultado = CLASES.FUNCIONES.XMLError("El AccountCode proporcionado no pertenece a una licencia válida.")
    '        ElseIf CLASES.FUNCIONES.ValidaLicencia(xmlDoc, _version, AccountCode, rfcEmisor, rfcReceptor, fechaFactura) = False Then
    '            strResultado = CLASES.FUNCIONES.XMLError("El AccountCode proporcionado es inválido o ha expirado.")
    '        Else
    '            strResultado = validador.IdentificaTipoComprobante(xmlDoc, _version, Server.MapPath("~\CER"), False, True)

    '            strResultado = ConvierteANuevaVersion(strResultado, Factura)

    '            Try
    '                InsertaRegistro(rfcEmisor, rfcReceptor, AccountCode, fechaFactura)
    '            Catch ex As Exception
    '            End Try

    '            Try
    '                InsertaResultado(rfcEmisor, rfcReceptor, AccountCode, fechaFactura, strResultado)
    '            Catch ex As Exception
    '            End Try
    '        End If

    '    Catch ex As Exception
    '        Ticket.SendTicket("Excepción en el WS de validacion: validaComprobante", ex)
    '        strResultado = CLASES.FUNCIONES.XMLError("Ocurrió una excepción al validar el comprobante. #001")
    '    End Try

    '    Return strResultado
    'End Function

    Public Function ConvierteANuevaVersion(ByVal _comprobante As String, ByVal _factura As String) As String
        Dim strNuevaVersion As String = ""
        Dim xmlViejoComprobante As New XmlDocument
        Dim xmlNuevoComprobante As New XmlDocument
        Dim elemValidacion As XmlElement
        Dim attValidacion As XmlAttribute
        Dim nodoValidacion As XmlNode
        Dim sumaValidados As Int64 = 0
        Dim sumaValidos As Int64 = 0
        Dim sumaInvalidos As Int64 = 0
        Dim sumaAlertas As Int64 = 0
        Dim sumaRegistroSAT As Int64 = 0
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""
        Dim flgError As String = "False"

        Try
            xmlViejoComprobante.LoadXml("<Resultado Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" NoRegistroSAT=""0"" EstadoId=""0"" Estado="""" Serie="""" Folio=""""><Validaciones Nombre=""Validación SAT"" Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" NoRegistroSAT=""0"" EstadoId=""0"" Estado=""""></Validaciones><Validaciones Nombre=""Validación de Estructura"" Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" NoRegistroSAT=""0"" EstadoId=""0"" Estado=""""></Validaciones><Validaciones Nombre=""Validación de Contenido"" Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" NoRegistroSAT=""0"" EstadoId=""0"" Estado=""""></Validaciones><Validaciones Nombre=""Validación de Estatus SAT"" Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" NoRegistroSAT=""0"" EstadoId=""0"" Estado=""""></Validaciones></Resultado>")
            xmlNuevoComprobante.LoadXml(_comprobante)
            'xmlDoc.OuterXml = Replace(xmlDoc.OuterXml, vbCrLf, "")
            'xmlDoc = Replace(xmlDoc, Chr(10), Chr(13))

            '   Resultado
            xmlViejoComprobante("Resultado").Attributes("NoValidaciones").Value = xmlNuevoComprobante("Resultado").Attributes("NoValidaciones").Value
            xmlViejoComprobante("Resultado").Attributes("NoValidos").Value = xmlNuevoComprobante("Resultado").Attributes("NoValidos").Value
            xmlViejoComprobante("Resultado").Attributes("NoInvalidos").Value = xmlNuevoComprobante("Resultado").Attributes("NoInvalidos").Value
            xmlViejoComprobante("Resultado").Attributes("NoAlertas").Value = xmlNuevoComprobante("Resultado").Attributes("NoAlertas").Value
            xmlViejoComprobante("Resultado").Attributes("NoRegistroSAT").Value = xmlNuevoComprobante("Resultado").Attributes("NoRegistroSAT").Value
            xmlViejoComprobante("Resultado").Attributes("EstadoId").Value = xmlNuevoComprobante("Resultado").Attributes("EstadoId").Value
            xmlViejoComprobante("Resultado").Attributes("Estado").Value = xmlNuevoComprobante("Resultado").Attributes("Estado").Value
            xmlViejoComprobante("Resultado").Attributes("Error").Value = xmlNuevoComprobante("Resultado").Attributes("Error").Value
            xmlViejoComprobante("Resultado").Attributes("MotivoError").Value = xmlNuevoComprobante("Resultado").Attributes("MotivoError").Value

            Try
                xmlViejoComprobante("Resultado").Attributes("Serie").Value = xmlNuevoComprobante("Resultado").Item("Encabezado").Attributes("Serie").Value
                xmlViejoComprobante("Resultado").Attributes("Folio").Value = xmlNuevoComprobante("Resultado").Item("Encabezado").Attributes("Folio").Value

            Catch ex As Exception
            End Try

            Try
                flgError = xmlNuevoComprobante("Resultado").Attributes("Error").Value
            Catch ex As Exception
                flgError = "True"
            End Try

            If flgError = "False" Then

                ''   Grupo SAT
                nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=1]")
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").Attributes("NoValidaciones").Value = nodoValidacion.Attributes("NoValidaciones").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").Attributes("NoValidos").Value = nodoValidacion.Attributes("NoValidos").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").Attributes("NoInvalidos").Value = nodoValidacion.Attributes("NoInvalidos").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").Attributes("NoAlertas").Value = nodoValidacion.Attributes("NoAlertas").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").Attributes("EstadoId").Value = nodoValidacion.Attributes("EstadoId").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").Attributes("Estado").Value = nodoValidacion.Attributes("Estado").Value


                If nodoValidacion.ChildNodes.Count > 0 Then
                    For Each _nodo As XmlNode In nodoValidacion.ChildNodes
                        elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                        attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                        attValidacion.Value = _nodo.Attributes("Nombre").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                        attValidacion.Value = _nodo.Attributes("Descripcion").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                        attValidacion.Value = _nodo.Attributes("Error").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                        attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                        attValidacion.Value = _nodo.Attributes("Estado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                        attValidacion.Value = _nodo.Attributes("EstadoId").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").AppendChild(elemValidacion)
                    Next
                Else
                    elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                    attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                    attValidacion.Value = "Grupo de Validación SAT"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                    attValidacion.Value = "Todas las validaciones fueron exitosas."
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                    attValidacion.Value = "False"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                    attValidacion.Value = "Todas las validaciones fueron exitosas."
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                    attValidacion.Value = "Válido"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                    attValidacion.Value = "1"
                    elemValidacion.Attributes.Append(attValidacion)

                    xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación SAT']").AppendChild(elemValidacion)
                End If

                '' Grupo Estatus
                nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=6]")
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").Attributes("NoValidaciones").Value = nodoValidacion.Attributes("NoValidaciones").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").Attributes("NoValidos").Value = nodoValidacion.Attributes("NoValidos").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").Attributes("NoInvalidos").Value = nodoValidacion.Attributes("NoInvalidos").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").Attributes("NoAlertas").Value = nodoValidacion.Attributes("NoAlertas").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").Attributes("NoRegistroSAT").Value = nodoValidacion.Attributes("NoRegistroSAT").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").Attributes("EstadoId").Value = nodoValidacion.Attributes("EstadoId").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").Attributes("Estado").Value = nodoValidacion.Attributes("Estado").Value


                If nodoValidacion.ChildNodes.Count > 0 Then
                    For Each _nodo As XmlNode In nodoValidacion.ChildNodes
                        elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                        attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                        attValidacion.Value = _nodo.Attributes("Nombre").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                        attValidacion.Value = _nodo.Attributes("Descripcion").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                        attValidacion.Value = _nodo.Attributes("Error").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                        'If _nodo.Attributes("EstadoId").Value = 4 Then
                        '    _nodo.Attributes("InfoResultado").Value = "Este comprobante no se encuentra registrado en los controles del Servicio de Administración Tributaria, reporte la situación al emisor."
                        '    attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                        'ElseIf _nodo.Attributes("EstadoId").Value = 3 Then
                        '    '_nodo.Attributes("InfoResultado").Value = "Comprobante cancelado, reporte la situación al emisor."
                        '    attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                        'End If
                        attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                        attValidacion.Value = _nodo.Attributes("Estado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                        attValidacion.Value = _nodo.Attributes("EstadoId").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").AppendChild(elemValidacion)
                    Next
                Else
                    elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                    attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                    attValidacion.Value = "Validación de Estatus"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                    attValidacion.Value = "Comprobante Vigente en el repositorio del SAT."
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                    attValidacion.Value = "False"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                    attValidacion.Value = "Comprobante Vigente en el repositorio del SAT."
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                    attValidacion.Value = "Válido"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                    attValidacion.Value = "1"
                    elemValidacion.Attributes.Append(attValidacion)

                    xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estatus SAT']").AppendChild(elemValidacion)
                End If


                ''   Grupo Estructura
                nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=2]")
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").Attributes("NoValidaciones").Value = nodoValidacion.Attributes("NoValidaciones").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").Attributes("NoValidos").Value = nodoValidacion.Attributes("NoValidos").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").Attributes("NoInvalidos").Value = nodoValidacion.Attributes("NoInvalidos").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").Attributes("NoAlertas").Value = nodoValidacion.Attributes("NoAlertas").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").Attributes("EstadoId").Value = nodoValidacion.Attributes("EstadoId").Value
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").Attributes("Estado").Value = nodoValidacion.Attributes("Estado").Value


                If nodoValidacion.ChildNodes.Count > 0 Then
                    For Each _nodo As XmlNode In nodoValidacion.ChildNodes
                        elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                        attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                        attValidacion.Value = _nodo.Attributes("Nombre").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                        attValidacion.Value = _nodo.Attributes("Descripcion").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                        attValidacion.Value = _nodo.Attributes("Error").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                        attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                        attValidacion.Value = _nodo.Attributes("Estado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                        attValidacion.Value = _nodo.Attributes("EstadoId").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").AppendChild(elemValidacion)
                    Next
                Else
                    elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                    attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                    attValidacion.Value = "Grupo de Validación de Estructura"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                    attValidacion.Value = "Todas las validaciones fueron exitosas."
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                    attValidacion.Value = "False"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                    attValidacion.Value = "Todas las validaciones fueron exitosas."
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                    attValidacion.Value = "Válido"
                    elemValidacion.Attributes.Append(attValidacion)

                    attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                    attValidacion.Value = "1"
                    elemValidacion.Attributes.Append(attValidacion)

                    xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Estructura']").AppendChild(elemValidacion)
                End If

                ''   Grupo Contenido
                nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=3]")
                sumaValidados += CInt(nodoValidacion.Attributes("NoValidaciones").Value)
                sumaValidos += CInt(nodoValidacion.Attributes("NoValidos").Value)
                sumaInvalidos += CInt(nodoValidacion.Attributes("NoInvalidos").Value)
                sumaAlertas += CInt(nodoValidacion.Attributes("NoAlertas").Value)

                nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=4]")
                sumaValidados += CInt(nodoValidacion.Attributes("NoValidaciones").Value)
                sumaValidos += CInt(nodoValidacion.Attributes("NoValidos").Value)
                sumaInvalidos += CInt(nodoValidacion.Attributes("NoInvalidos").Value)
                sumaAlertas += CInt(nodoValidacion.Attributes("NoAlertas").Value)

                Try
                    nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=5]")
                    sumaValidados += CInt(nodoValidacion.Attributes("NoValidaciones").Value)
                    sumaValidos += CInt(nodoValidacion.Attributes("NoValidos").Value)
                    sumaInvalidos += CInt(nodoValidacion.Attributes("NoInvalidos").Value)
                    sumaAlertas += CInt(nodoValidacion.Attributes("NoAlertas").Value)
                Catch ex As Exception

                End Try


                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("NoValidaciones").Value = sumaValidados
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("NoValidos").Value = sumaValidos
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("NoInvalidos").Value = sumaInvalidos
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("NoAlertas").Value = sumaAlertas

                If sumaInvalidos = 0 AndAlso sumaAlertas = 0 Then
                    strEstado = "Válido"
                    strEstadoId = "1"
                ElseIf sumaInvalidos = 0 Then
                    strEstado = "Alerta"
                    strEstadoId = "3"
                Else
                    strEstado = "Inválido"
                    strEstadoId = "2"
                End If

                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("EstadoId").Value = strEstadoId
                xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("Estado").Value = strEstado

                nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=3]")
                If nodoValidacion.ChildNodes.Count > 0 Then
                    For Each _nodo As XmlNode In nodoValidacion.ChildNodes
                        elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                        attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                        attValidacion.Value = _nodo.Attributes("Nombre").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                        attValidacion.Value = _nodo.Attributes("Descripcion").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                        attValidacion.Value = _nodo.Attributes("Error").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                        attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                        attValidacion.Value = _nodo.Attributes("Estado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                        attValidacion.Value = _nodo.Attributes("EstadoId").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").AppendChild(elemValidacion)
                    Next
                Else
                End If

                nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=4]")
                If nodoValidacion.ChildNodes.Count > 0 Then
                    For Each _nodo As XmlNode In nodoValidacion.ChildNodes
                        elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                        attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                        attValidacion.Value = _nodo.Attributes("Nombre").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                        attValidacion.Value = _nodo.Attributes("Descripcion").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                        attValidacion.Value = _nodo.Attributes("Error").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                        attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                        attValidacion.Value = _nodo.Attributes("Estado").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                        attValidacion.Value = _nodo.Attributes("EstadoId").Value
                        elemValidacion.Attributes.Append(attValidacion)

                        xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").AppendChild(elemValidacion)
                    Next
                Else
                End If

                Try
                    nodoValidacion = xmlNuevoComprobante("Resultado").SelectSingleNode("Grupo[@GrupoId=5]")
                    If nodoValidacion.ChildNodes.Count > 0 Then
                        For Each _nodo As XmlNode In nodoValidacion.ChildNodes
                            elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                            attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                            attValidacion.Value = _nodo.Attributes("Nombre").Value
                            elemValidacion.Attributes.Append(attValidacion)

                            attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                            attValidacion.Value = _nodo.Attributes("Descripcion").Value
                            elemValidacion.Attributes.Append(attValidacion)

                            attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                            attValidacion.Value = _nodo.Attributes("Error").Value
                            elemValidacion.Attributes.Append(attValidacion)

                            attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                            attValidacion.Value = _nodo.Attributes("InfoResultado").Value
                            elemValidacion.Attributes.Append(attValidacion)

                            attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                            attValidacion.Value = _nodo.Attributes("Estado").Value
                            elemValidacion.Attributes.Append(attValidacion)

                            attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                            attValidacion.Value = _nodo.Attributes("EstadoId").Value
                            elemValidacion.Attributes.Append(attValidacion)

                            xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").AppendChild(elemValidacion)
                        Next
                        'Else
                    End If

                Catch ex As Exception

                End Try

                Try
                    If xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").ChildNodes.Count = 0 Then
                        elemValidacion = xmlViejoComprobante.CreateElement("Validacion")

                        attValidacion = xmlViejoComprobante.CreateAttribute("Nombre")
                        attValidacion.Value = "Grupo de Validación de Contenido"
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Descripcion")
                        attValidacion.Value = "Todas las validaciones fueron exitosas."
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Error")
                        attValidacion.Value = "False"
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Motivo")
                        attValidacion.Value = "Todas las validaciones fueron exitosas."
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("Estado")
                        attValidacion.Value = "Válido"
                        elemValidacion.Attributes.Append(attValidacion)

                        attValidacion = xmlViejoComprobante.CreateAttribute("EstadoId")
                        attValidacion.Value = "1"
                        elemValidacion.Attributes.Append(attValidacion)

                        xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").AppendChild(elemValidacion)
                    End If
                Catch ex As Exception

                End Try

            End If

            strNuevaVersion = xmlViejoComprobante.OuterXml

            Return strNuevaVersion

        Catch ex As Exception
            Ticket.SendTicketDetalle("Error al convertir xml.", _factura)
        End Try
    End Function

    Private Sub InsertaRegistro(ByVal _rfcEmisor As String, ByVal _rfcReceptor As String, ByVal _accountCode As String, ByVal _fecha As String)
        Dim conString = CLASES.FUNCIONES.conString
        Dim cmdPerm As SqlCommand
        Dim conPerm As SqlConnection


        Try
            Try
                Dim tmpFecha As String = ""
                tmpFecha = CDate(_fecha)
            Catch ex As Exception
                _fecha = "1900-01-01"
            End Try

            conPerm = New SqlConnection(conString)
            conPerm.Open()
            cmdPerm = New SqlCommand("spINSValidacionRegistro", conPerm)
            cmdPerm.CommandType = CommandType.StoredProcedure

            cmdPerm.Parameters.Add("@RFCEmisor", SqlDbType.VarChar).Value = _rfcEmisor
            cmdPerm.Parameters.Add("@RFCReceptor", SqlDbType.VarChar).Value = _rfcReceptor
            cmdPerm.Parameters.Add("@AccountCode", SqlDbType.VarChar).Value = _accountCode
            cmdPerm.Parameters.Add("@FechaFactura", SqlDbType.DateTime).Value = _fecha
            cmdPerm.ExecuteNonQuery()

            conPerm.Close()

        Catch ex As Exception
            Ticket.SendTicket("Error al insertar registro exitoso.", ex)
        Finally
            If Not conPerm Is Nothing Then
                conPerm.Dispose()
            End If
        End Try
    End Sub

    Private Sub InsertaResultado(ByVal _rfcEmisor As String, ByVal _rfcReceptor As String, ByVal _accountCode As String, ByVal _fecha As String, ByVal _resultado As String)
        Dim conString = CLASES.FUNCIONES.conString
        Dim cmdPerm As SqlCommand
        Dim conPerm As SqlConnection

        Try

            Try
                Dim _fechaDate As Date
                _fechaDate = CDate(_fecha)
            Catch ex As Exception
                _fecha = "2000-01-01"
            End Try

            conPerm = New SqlConnection(conString)
            conPerm.Open()
            cmdPerm = New SqlCommand("spINSValidacionResultado", conPerm)
            cmdPerm.CommandType = CommandType.StoredProcedure

            cmdPerm.Parameters.Add("@AccountCode", SqlDbType.VarChar).Value = _accountCode
            cmdPerm.Parameters.Add("@FechaFactura", SqlDbType.DateTime).Value = _fecha
            cmdPerm.Parameters.Add("@RFCEmisor", SqlDbType.VarChar).Value = _rfcEmisor
            cmdPerm.Parameters.Add("@RFCReceptor", SqlDbType.VarChar).Value = _rfcReceptor
            cmdPerm.Parameters.Add("@Resultado", SqlDbType.VarChar).Value = _resultado
            cmdPerm.ExecuteNonQuery()

            conPerm.Close()

        Catch ex As Exception
            Ticket.SendTicket("Error al insertar resultado exitoso.", ex)
        Finally
            If Not conPerm Is Nothing Then
                conPerm.Dispose()
            End If
        End Try
    End Sub

    Public Function removerNull(ByVal texInt As String) As String
        Dim texOut As New StringBuilder()
        Dim current As Integer
        If texInt Is Nothing OrElse texInt = String.Empty Then
            Return String.Empty
        End If

        For i As Integer = 0 To texInt.Length - 1
            current = AscW(texInt(i))
            If (current = &H9 OrElse current = &HA OrElse current = &HD) OrElse ((current >= &H20) AndAlso (current <= &HD7FF)) OrElse ((current >= &HE000) AndAlso (current <= &HFFFD)) OrElse ((current >= &H10000) AndAlso (current <= &H10FFFF)) Then
                texOut.Append(ChrW(current))
            End If
        Next

        Return texOut.ToString()
    End Function

    <WebMethod(Description:="Obtiene el listado de RFCs")> _
    Public Function GETListadoRFCs(ByVal AccountCode As String) As String
        Dim cmdLista As SqlCommand = Nothing
        Dim conLista As SqlConnection = Nothing
        Dim adpLista As New SqlDataAdapter
        Dim dtLista As New DataTable
        Dim _esValido As Boolean = False
        Dim _xmlDoc As New XmlDocument
        Dim _elem As XmlElement
        Dim _att As XmlAttribute
        Dim _lista As XmlElement
        Dim conString = CLASES.FUNCIONES.conString

        Try
            conLista = New SqlConnection(conString)
            cmdLista = New SqlCommand("spSELRFCS", conLista)
            cmdLista.CommandType = CommandType.StoredProcedure

            cmdLista.Parameters.Add("@AccountCode", SqlDbType.VarChar).Value = AccountCode
            adpLista.SelectCommand = cmdLista
            adpLista.Fill(dtLista)

            _lista = _xmlDoc.CreateElement("Resultado")

            For Each _row As DataRow In dtLista.Rows
                _elem = _xmlDoc.CreateElement("RFC")
                For _col As Int32 = 0 To dtLista.Columns.Count - 1
                    _att = _xmlDoc.CreateAttribute(dtLista.Columns(_col).ColumnName)
                    _att.Value = _row.Item(_col)
                    _elem.Attributes.Append(_att)
                Next
                _lista.AppendChild(_elem)
            Next
            _xmlDoc.AppendChild(_lista)

            Return _xmlDoc.OuterXml
        Catch ex As Exception
            Ticket.SendTicket("Error al obtener lista de RFCS.", ex)
            Return Nothing
        Finally
            If Not conLista Is Nothing Then conLista.Dispose()
            If Not cmdLista Is Nothing Then cmdLista.Dispose()
            If Not adpLista Is Nothing Then adpLista.Dispose()
        End Try
    End Function

End Class