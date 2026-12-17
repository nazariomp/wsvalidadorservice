Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports System.ComponentModel
Imports System.Xml
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Threading

' To allow this Web Service to be called from script, using ASP.NET AJAX, uncomment the following line.
' <System.Web.Script.Services.ScriptService()> _
<System.Web.Services.WebService(Namespace:="http://tempuri.org/")> _
<System.Web.Services.WebServiceBinding(ConformsTo:=WsiProfiles.BasicProfile1_1)> _
<ToolboxItem(False)> _
Public Class servicioValidacion
    Inherits System.Web.Services.WebService

    'Public Authentication As AuthHeader
    Dim nmsp20 As String = "http://www.sat.gob.mx/cfd/2"
    Dim nmsp30 As String = "http://www.sat.gob.mx/cfd/3"

    <WebMethod(Description:="Valida un comprobante CFD o CFDI")> _
  Public Function ValidarFactura(ByVal Factura As String, ByVal version As Decimal, ByVal AccountCode As String) As String
        Dim xmlDoc As New XmlDocument
        Dim strResultado As String = ""
        Dim permiteValidacion As Boolean = False
        Dim rfcEmisor As String = ""
        Dim rfcReceptor As String = ""
        Dim fechaFactura As String = ""

        Try
            Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")

            If AccountCode.Trim = "" OrElse Not EsGuid(AccountCode) Then
                strResultado = CLASSES.FUNCIONES.XMLError("El AccountCode proporcionado no es válido.")
            Else
                Try
                    xmlDoc.LoadXml(Factura)
                    version = GetVersion(xmlDoc)
                    permiteValidacion = ValidaPermisos(xmlDoc, version, AccountCode, rfcEmisor, rfcReceptor, fechaFactura)

                    If permiteValidacion Then
                        strResultado = ValidaComprobante.IdentificaTipoComprobante(xmlDoc, version, Server.MapPath("~\CER"), False)
                        strResultado = ConvierteANuevaVersion(strResultado)

                        InsertaRegistro(rfcEmisor, rfcReceptor, AccountCode, fechaFactura)
                        InsertaResultado(rfcEmisor, rfcReceptor, AccountCode, fechaFactura, strResultado)
                    Else
                        strResultado = CLASSES.FUNCIONES.XMLError("El AccountCode proporcionado es inválido o ha expirado. Verifique que el R.F.C. se encuentre bien escrito o que sea un R.F.C. permitido.")
                    End If
                Catch ex As Exception
                    strResultado = CLASSES.FUNCIONES.XMLError("Verifique que el comprobante proporcionado sea un CFD o CFDI válido.")
                End Try
            End If



        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: ValidarFactura", ex)
            strResultado = CLASSES.FUNCIONES.XMLError("Internal Error #001.")
        End Try
        Return strResultado
    End Function


    ' <SoapHeader("Authentication", Required:=True), _
    '<WebMethod(Description:="Valida un comprobante CFD o CFDI")> _
    'Public Function ValidarFactura(ByVal Factura As String, ByVal version As Decimal, ByVal AccountCode As String) As String
    '    Dim xmlDoc As New XmlDocument
    '    Dim strResultado As String = ""
    '    Dim permiteValidacion As Boolean = False
    '    Dim rfcEmisor As String = ""
    '    Dim rfcReceptor As String = ""
    '    Dim fechaFactura As String = ""

    '    Try
    '        Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")

    '        If AccountCode.Trim = "" OrElse Not EsGuid(AccountCode) Then
    '            strResultado = CLASSES.FUNCIONES.XMLError("El AccountCode proporcionado no es válido.")
    '        Else
    '            Try
    '                xmlDoc.LoadXml(Factura)
    '                version = GetVersion(xmlDoc)
    '                permiteValidacion = ValidaPermisos(xmlDoc, version, AccountCode, rfcEmisor, rfcReceptor, fechaFactura)

    '                If permiteValidacion Then
    '                    strResultado = ValidaComprobante.IdentificaTipoComprobante(xmlDoc, version, Server.MapPath("~\CER"), True)
    '                    Try
    '                        InsertaRegistro(rfcEmisor, rfcReceptor, AccountCode, fechaFactura)
    '                    Catch ex As Exception

    '                    End Try
    '                    Try
    '                        InsertaResultado(rfcEmisor, rfcReceptor, AccountCode, fechaFactura, strResultado)
    '                    Catch ex As Exception

    '                    End Try
    '                Else
    '                    strResultado = CLASSES.FUNCIONES.XMLError("Licencia inválida o expirada para los R.F.C. proporcionados")
    '                End If

    '            Catch ex As Exception
    '                strResultado = CLASSES.FUNCIONES.XMLError("Verifique que el comprobante proporcionado sea un CFD o CFDI válido.")
    '            End Try
    '        End If
    '    Catch ex As Exception
    '        Ticket.SendTicket("Excepción en el WS de validacion: ValidarFactura", ex)
    '        strResultado = CLASSES.FUNCIONES.XMLError("Internal Error #001.")
    '    End Try
    '    Return strResultado
    'End Function

    ' <SoapHeader("Authentication", Required:=True), _
    <WebMethod(Description:="Valida un comprobante CFD o CFDI")> _
    Public Function PreValidarFactura(ByVal Factura As String, ByVal version As Decimal, ByVal AccountCode As String) As String
        Dim xmlDoc As New XmlDocument
        Dim strResultado As String = ""
        Dim permiteValidacion As Boolean = False
        Dim rfcEmisor As String = ""
        Dim rfcReceptor As String = ""
        Dim fechaFactura As String = ""

        Try
            Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")

            If AccountCode.Trim = "" OrElse Not EsGuid(AccountCode) Then
                strResultado = CLASSES.FUNCIONES.XMLError("El AccountCode proporcionado no es válido.")
            Else
                Try
                    xmlDoc.LoadXml(Factura)
                    version = GetVersion(xmlDoc)
                    permiteValidacion = ValidaPermisos(xmlDoc, version, AccountCode, rfcEmisor, rfcReceptor, fechaFactura)

                    If permiteValidacion Then
                        strResultado = ValidaComprobante.IdentificaTipoComprobante(xmlDoc, version, Server.MapPath("~\CER"), False)
                        strResultado = ConvierteANuevaVersion(strResultado)
                        InsertaRegistro(rfcEmisor, rfcReceptor, AccountCode, fechaFactura)
                        InsertaResultado(rfcEmisor, rfcReceptor, AccountCode, fechaFactura, strResultado)
                    Else
                        strResultado = CLASSES.FUNCIONES.XMLError("El AccountCode proporcionado es inválido o ha expirado. Verifique que el R.F.C. se encuentre bien escrito o que sea un R.F.C. permitido.")
                    End If

                Catch ex As Exception
                    strResultado = CLASSES.FUNCIONES.XMLError("Verifique que el comprobante proporcionado sea un CFD o CFDI válido.")
                End Try
            End If
        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: ValidarFactura", ex)
            strResultado = CLASSES.FUNCIONES.XMLError("Internal Error #001.")
        End Try
        Return strResultado
    End Function

    '' <SoapHeader("Authentication", Required:=True), _
    '<WebMethod(Description:="Valida un comprobante CFD o CFDI")> _
    'Public Function ValidarFactura2012(ByVal Factura As String, ByVal AccountCode As String, Optional ByVal flagValidaSello As Boolean = True) As String
    '    Dim xmlDoc As New XmlDocument
    '    Dim strResultado As String = ""
    '    Dim permiteValidacion As Boolean = False
    '    Dim rfcEmisor As String = ""
    '    Dim rfcReceptor As String = ""
    '    Dim fechaFactura As String = ""
    '    Dim version As Integer = 0
    '    Try
    '        Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")

    '        If AccountCode.Trim = "" OrElse Not EsGuid(AccountCode) Then
    '            strResultado = CLASSES.FUNCIONES.XMLError("El AccountCode proporcionado no es válido.")
    '        Else
    '            Try
    '                xmlDoc.LoadXml(Factura)
    '                version = GetVersion(xmlDoc)
    '                permiteValidacion = ValidaPermisos(xmlDoc, version, AccountCode, rfcEmisor, rfcReceptor, fechaFactura)

    '                If permiteValidacion Then
    '                    strResultado = ValidaComprobante.IdentificaTipoComprobante(xmlDoc, version, Server.MapPath("~\CER"), flagValidaSello)
    '                    InsertaRegistro(rfcEmisor, rfcReceptor, AccountCode, fechaFactura)
    '                    InsertaResultado(rfcEmisor, rfcReceptor, AccountCode, fechaFactura, strResultado)
    '                Else
    '                    strResultado = CLASSES.FUNCIONES.XMLError("Licencia inválida o expirada para los R.F.C. proporcionados")
    '                End If

    '            Catch ex As Exception
    '                strResultado = CLASSES.FUNCIONES.XMLError("Verifique que el comprobante proporcionado sea un CFD o CFDI válido.")
    '            End Try
    '        End If
    '    Catch ex As Exception
    '        Ticket.SendTicket("Excepción en el WS de validacion: ValidarFactura", ex)
    '        strResultado = CLASSES.FUNCIONES.XMLError("Internal Error #001.")
    '    End Try
    '    Return strResultado
    'End Function

    Private Function ValidaPermisos(ByVal _xmlDoc As XmlDocument, ByVal _version As Integer, ByVal _accountCode As String, ByRef _rfcEmisor As String, ByRef _rfcReceptor As String, ByRef _fechaFactura As String) As Integer
        Dim _permitir As Boolean = False
        Dim ns_fact As String = ""
        Dim RFCEmisor As String = ""
        Dim RFCReceptor As String = ""
        Dim Lic(1) As String

        Try
            '   0=Permitido
            '   1=No Permitido
            '   2=Expirado
            Lic(0) = "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7"
            Lic(1) = "F0BFCFA6-237E-45C6-93AE-D6ACD0B0AF4C"

            If _version = 2 OrElse _version = 2.2 Then
                ns_fact = nmsp20
            ElseIf _version = 3 OrElse _version = 3.2 Then
                ns_fact = nmsp30
            End If

            Try
                RFCEmisor = Replace(Replace(_xmlDoc("Comprobante", ns_fact).Item("Emisor", ns_fact).Attributes("rfc").Value, " ", ""), "-", "")
                _rfcEmisor = RFCEmisor
            Catch ex As Exception
                RFCEmisor = ""
                _rfcEmisor = ""
            End Try

            Try
                RFCReceptor = Replace(Replace(_xmlDoc("Comprobante", ns_fact).Item("Receptor", ns_fact).Attributes("rfc").Value, " ", ""), "-", "")
                _rfcReceptor = RFCReceptor
            Catch ex As Exception
                RFCReceptor = ""
                _rfcReceptor = ""
            End Try

            Try
                _fechaFactura = _xmlDoc("Comprobante", ns_fact).Attributes("fecha").Value
            Catch ex As Exception
                _fechaFactura = "1900-01-01"
            End Try

            For no_Lic As Int16 = 0 To Lic.Length - 1
                If _accountCode = Lic(no_Lic) Then
                    Return True
                End If
            Next

            If ObtienePermiso(RFCEmisor, _accountCode) Then
                _permitir = True
            ElseIf ObtienePermiso(RFCReceptor, _accountCode) Then
                _permitir = True
            End If

        Catch ex As Exception
            _permitir = False
        End Try
        Return _permitir
    End Function

    Private Function ObtienePermiso(ByVal _rfc As String, ByVal _accountCode As String) As Boolean
        Dim cmdPerm As SqlCommand
        Dim conPerm As SqlConnection
        Dim adpPerm As New SqlDataAdapter
        Dim dtPerm As New DataTable
        Dim _esValido As Boolean = False
        Dim conString = CLASSES.FUNCIONES.conString

        Try
            conPerm = New SqlConnection(conString)
            cmdPerm = New SqlCommand("spCONValidacion", conPerm)
            cmdPerm.CommandType = CommandType.StoredProcedure

            cmdPerm.Parameters.Add("@RFC", SqlDbType.VarChar).Value = _rfc
            cmdPerm.Parameters.Add("@AccountCode", SqlDbType.VarChar).Value = _accountCode
            adpPerm.SelectCommand = cmdPerm
            adpPerm.Fill(dtPerm)

            If dtPerm.Rows.Count > 0 Then
                If dtPerm.Rows(0).Item("Vigente") Then
                    _esValido = True
                End If
            End If

        Catch ex As Exception
            _esValido = False
            Ticket.SendTicket("Error al validar permisos.", ex)
        Finally
            If Not conPerm Is Nothing Then
                conPerm.Dispose()
            End If
        End Try
        Return _esValido
    End Function

    Private Sub InsertaRegistro(ByVal _rfcEmisor As String, ByVal _rfcReceptor As String, ByVal _accountCode As String, ByVal _fecha As String)
        Dim conString = CLASSES.FUNCIONES.conString
        Dim cmdPerm As SqlCommand
        Dim conPerm As SqlConnection


        Try


            Try
                Dim tmpFecha As String = ""
                tmpFecha = CDate(_fecha)
            Catch ex As Exception
                _fecha = "2000-01-01"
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
        Dim conString = CLASSES.FUNCIONES.conString
        Dim cmdPerm As SqlCommand
        Dim conPerm As SqlConnection


        Try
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

    Dim isGuid As Regex = New Regex("^(\{){0,1}[0-9a-fA-F]{8}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{12}(\}){0,1}$", RegexOptions.Compiled)

    Private Function EsGuid(ByVal candidate As String) As Boolean
        Dim isValid As Boolean = False
        If (Not (candidate) Is Nothing) Then
            If isGuid.IsMatch(candidate) Then
                isValid = True
            End If
        End If
        Return isValid
    End Function

    <WebMethod(Description:="Obtiene el listado de RFCs")> _
    Public Function GETListadoRFCs(ByVal AccountCode As String) As String
        Dim cmdLista As SqlCommand
        Dim conLista As SqlConnection
        Dim adpLista As New SqlDataAdapter
        Dim dtLista As New DataTable
        Dim _esValido As Boolean = False
        Dim _xmlDoc As New XmlDocument
        Dim _elem As XmlElement
        Dim _att As XmlAttribute
        Dim _lista As XmlElement
        Dim conString = CLASSES.FUNCIONES.conString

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
            If Not conLista Is Nothing Then
                conLista.Dispose()
            End If
        End Try
    End Function

    Private Function GetVersion(ByVal _xmlDoc As XmlDocument) As Decimal
        Dim _version As Decimal = 0
        Dim manager As XmlNamespaceManager

        Try
            manager = New XmlNamespaceManager(_xmlDoc.NameTable)
            Try
                manager.AddNamespace("nmsFac", nmsp20)
                _version = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("version").Value
            Catch ex As Exception
                _version = 0
            End Try

            If _version = 0 Then
                Try
                    manager.RemoveNamespace("nmsFac", nmsp20)
                    manager.AddNamespace("nmsFac", nmsp30)
                    _version = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("version").Value
                Catch ex As Exception
                    _version = 0
                End Try
            End If

            Return _version
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function ConvierteANuevaVersion(ByVal _comprobante As String) As String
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
        Dim strEstado As String = ""
        Dim strEstadoId As String = ""

        Try
            xmlViejoComprobante.LoadXml("<Resultado Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" EstadoId=""0"" Estado=""""><Validaciones Nombre=""Validación SAT"" Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" EstadoId=""0"" Estado=""""></Validaciones><Validaciones Nombre=""Validación de Estructura"" Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" EstadoId=""0"" Estado=""""></Validaciones><Validaciones Nombre=""Validación de Contenido"" Error=""False"" MotivoError="""" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" EstadoId=""0"" Estado=""""></Validaciones></Resultado>")
            _comprobante = Replace(_comprobante, "&", "&amp;")
            xmlNuevoComprobante.LoadXml(_comprobante)

            '   Resultado
            xmlViejoComprobante("Resultado").Attributes("NoValidaciones").Value = xmlNuevoComprobante("Resultado").Attributes("NoValidaciones").Value
            xmlViejoComprobante("Resultado").Attributes("NoValidos").Value = xmlNuevoComprobante("Resultado").Attributes("NoValidos").Value
            xmlViejoComprobante("Resultado").Attributes("NoInvalidos").Value = xmlNuevoComprobante("Resultado").Attributes("NoInvalidos").Value
            xmlViejoComprobante("Resultado").Attributes("NoAlertas").Value = xmlNuevoComprobante("Resultado").Attributes("NoAlertas").Value
            xmlViejoComprobante("Resultado").Attributes("EstadoId").Value = xmlNuevoComprobante("Resultado").Attributes("EstadoId").Value
            xmlViejoComprobante("Resultado").Attributes("Estado").Value = xmlNuevoComprobante("Resultado").Attributes("Estado").Value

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
                strEstado = "inválido"
                strEstadoId = "2"
            End If

            xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("EstadoId").Value = strEstado
            xmlViejoComprobante("Resultado").SelectSingleNode("Validaciones[@Nombre='Validación de Contenido']").Attributes("Estado").Value = strEstadoId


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

            strNuevaVersion = xmlViejoComprobante.OuterXml

            Return strNuevaVersion

        Catch ex As Exception

        End Try
    End Function

End Class