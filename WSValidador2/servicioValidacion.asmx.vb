Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports System.ComponentModel
Imports System.Threading
Imports System.Globalization
Imports System.Xml
Imports System.Data.SqlClient

' To allow this Web Service to be called from script, using ASP.NET AJAX, uncomment the following line.
' <System.Web.Script.Services.ScriptService()> _
<System.Web.Services.WebService(Namespace:="http://tempuri.org/")> _
<System.Web.Services.WebServiceBinding(ConformsTo:=WsiProfiles.BasicProfile1_1)> _
<ToolboxItem(False)> _
Public Class servicioValidacion
    Inherits System.Web.Services.WebService

    <WebMethod(Description:="Consulta el no. de validaciones en un rango de fecha específico.")> _
    Public Function consultaValidaciones(ByVal _accountCode As String, ByVal _fechaInicio As Date, ByVal _fechaFin As Date) As String
        Dim strConsulta As String = ""

        Try

            strConsulta = ConsultaValidacionesCuenta(_accountCode, _fechaInicio, _fechaFin)

        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: consultaValidaciones", ex)
            strConsulta = CLASES.FUNCIONES.XMLErrorConsulta("Ocurrió una excepción al consultar las validaciones. #101")
        End Try

        Return strConsulta
    End Function

    <WebMethod(Description:="Valida un comprobante CFD o CFDI")> _
    Public Function validaComprobante(ByVal _comprobante As String, ByVal _accountCode As String, ByVal _mostrarSoloInvalidos As Boolean) As String
        Dim strResultado As String = ""
        Dim xmlDoc As New XmlDocument
        Dim version As Decimal
        Dim rfcEmisor As String = ""
        Dim rfcReceptor As String = ""
        Dim fechaFactura As String = ""

        Try
            Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")

            Try
                xmlDoc.PreserveWhitespace = True
                xmlDoc.LoadXml(_comprobante)
                version = CLASES.FUNCIONES.GetVersion(xmlDoc)
            Catch ex As Exception
                xmlDoc = Nothing
            End Try


            If xmlDoc Is Nothing Then
                strResultado = CLASES.FUNCIONES.XMLError("El comprobante proporcionado no cumple con el estándar de un documento xml.")
            ElseIf _accountCode.Trim = "" OrElse Not CLASES.FUNCIONES.EsGuid(_accountCode) Then
                strResultado = CLASES.FUNCIONES.XMLError("El AccountCode proporcionado no pertenece a una licencia válida.")
            ElseIf CLASES.FUNCIONES.ValidaLicencia(xmlDoc, version, _accountCode, rfcEmisor, rfcReceptor, fechaFactura) = False Then
                strResultado = CLASES.FUNCIONES.XMLError("El AccountCode proporcionado es inválido o ha expirado. Verifique que el R.F.C. se encuentre bien escrito o que sea un R.F.C. permitido.")
            Else
                strResultado = validador.IdentificaTipoComprobante(xmlDoc, version, Server.MapPath("~\CER"), True, _mostrarSoloInvalidos)

                Try
                    InsertaRegistro(rfcEmisor, rfcReceptor, _accountCode, fechaFactura)
                Catch ex As Exception
                End Try

                Try
                    InsertaResultado(rfcEmisor, rfcReceptor, _accountCode, fechaFactura, strResultado)
                Catch ex As Exception
                End Try
            End If

        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: validaComprobante", ex)
            strResultado = CLASES.FUNCIONES.XMLError("Ocurrió una excepción al validar el comprobante. #001")
        End Try

        Return strResultado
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

    Private Function ConsultaValidacionesCuenta(ByVal _accountCode As String, ByVal _fechaInicio As Date, ByVal _fechaFin As Date) As String
        Dim conString = CLASES.FUNCIONES.conString
        Dim cmdVal As SqlCommand
        Dim conVal As SqlConnection
        Dim adpVal As New SqlDataAdapter
        Dim dtVal As New DataTable
        Dim strXML As String = "<Consulta Error=""False"" Descripcion=""Exito"" NoValidaciones=""0"" FechaInicio="""" FechaFin=""""></Consulta>"
        Dim xmlConsulta As New XmlDocument
        Dim elemConsulta As XmlElement
        Dim attConsulta As XmlAttribute

        Try

            xmlConsulta.LoadXml(strXML)

            conVal = New SqlConnection(conString)

            cmdVal = New SqlCommand("spSELConsultaValidaciones", conVal)
            cmdVal.CommandType = CommandType.StoredProcedure

            cmdVal.Parameters.Add("@AccountCode", SqlDbType.VarChar).Value = _accountCode
            cmdVal.Parameters.Add("@FechaInicio", SqlDbType.DateTime).Value = _fechaInicio
            cmdVal.Parameters.Add("@FechaFin", SqlDbType.DateTime).Value = _fechaFin
            adpVal.SelectCommand = cmdVal
            adpVal.Fill(dtVal)

            xmlConsulta("Consulta").Attributes("FechaInicio").Value = _fechaInicio
            xmlConsulta("Consulta").Attributes("FechaFin").Value = _fechaFin

            If dtVal.Rows.Count > 0 Then
                xmlConsulta("Consulta").Attributes("NoValidaciones").Value = dtVal.Rows(0).Item("Totales")

                For Each _row As DataRow In dtVal.Rows
                    elemConsulta = xmlConsulta.CreateElement("Detalle")


                    attConsulta = xmlConsulta.CreateAttribute("RFC")
                    attConsulta.Value = _row.Item("RFCEmisor")
                    elemConsulta.Attributes.Append(attConsulta)

                    attConsulta = xmlConsulta.CreateAttribute("NoValidaciones")
                    attConsulta.Value = _row.Item("NoValidaciones")
                    elemConsulta.Attributes.Append(attConsulta)

                    xmlConsulta("Consulta").AppendChild(elemConsulta)
                Next

            End If

            Return xmlConsulta.OuterXml

        Catch ex As Exception
            Ticket.SendTicket("Error al consultar las validaciones.", ex)
            Throw ex
        Finally

        End Try
    End Function

End Class