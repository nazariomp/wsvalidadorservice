Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports System.ComponentModel
Imports System.Xml
Imports System.Data.SqlClient

' To allow this Web Service to be called from script, using ASP.NET AJAX, uncomment the following line.
' <System.Web.Script.Services.ScriptService()> _
<System.Web.Services.WebService(Namespace:="http://tempuri.org/")> _
<System.Web.Services.WebServiceBinding(ConformsTo:=WsiProfiles.BasicProfile1_1)> _
<ToolboxItem(False)> _
Public Class Validador
    Inherits System.Web.Services.WebService

    Public Authentication As AuthHeader

    ' <SoapHeader("Authentication", Required:=True), _
    <WebMethod(Description:="Valida un comprobante CFD o CFDI")> _
        Public Function ValidarFactura(ByVal Factura As String, ByVal Version As Integer, ByVal CustomerKey As String) As String
        Dim xmlDoc As New XmlDocument
        Dim strResultado As String
        Dim permiteValidacion As Boolean = False

        Try

            xmlDoc.LoadXml(Factura)
            permiteValidacion = ValidaPermisos(xmlDoc, Version, CustomerKey)
            permiteValidacion = True
            If permiteValidacion Then
                strResultado = ValidaComprobante.IdentificaTipoComprobante(xmlDoc, Version)
            Else
                strResultado = CLASSES.FUNCIONES.XMLError("No existe una licencia válida para almenos uno de los R.F.C. contenidos en el comprobante.")
            End If

        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: ValidarFactura", ex)
            strResultado = CLASSES.FUNCIONES.XMLError("Internal Error #001.")
        End Try
        Return strResultado
    End Function

    Private Function ValidaPermisos(ByVal _xmlDoc As XmlDocument, ByVal _version As Integer, ByVal _customerKey As String) As Boolean
        Dim _permitir As Boolean = False
        Dim ns_fact As String = ""
        Dim RFCEmisor As String = ""
        Dim RFCReceptor As String = ""

        Try

            If _version = 2 Then
                ns_fact = "http://www.sat.gob.mx/cfd/2"
            ElseIf _version = 3 Then
                ns_fact = "http://www.sat.gob.mx/cfd/3"
            End If

            RFCEmisor = _xmlDoc("Comprobante", ns_fact).Item("Emisor", ns_fact).Attributes("rfc").Value
            RFCReceptor = _xmlDoc("Comprobante", ns_fact).Item("Receptor", ns_fact).Attributes("rfc").Value

            If ObtienePermiso(RFCEmisor, _customerKey) Then
                _permitir = True
            ElseIf ObtienePermiso(RFCReceptor, _customerKey) Then
                _permitir = True
            End If

        Catch ex As Exception
            _permitir = False
        End Try
        Return _permitir
    End Function

    Private Function ObtienePermiso(ByVal _rfc As String, ByVal _customerKey As String) As Boolean
        Dim conString = "Password=pylcom;Persist Security Info=True;User ID=sa;Initial Catalog=TimbreDigitalDB;Data Source=servidor1"
        Dim cmdPerm As SqlCommand
        Dim conPerm As SqlConnection
        Dim adpPerm As New SqlDataAdapter
        Dim dtPerm As New DataTable
        Dim _esValido As Boolean = False

        Try
            conPerm = New SqlConnection(conString)
            cmdPerm = New SqlCommand("spCONValidacion", conPerm)
            cmdPerm.CommandType = CommandType.StoredProcedure

            cmdPerm.Parameters.Add("@RFC", SqlDbType.VarChar).Value = _rfc
            cmdPerm.Parameters.Add("@CustomerKey", SqlDbType.VarChar).Value = _customerKey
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

End Class