Imports System.Xml
Imports System.Data.SqlClient
Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales
Imports System.IO
Imports System.Globalization
Imports System.Threading
Imports System.Net
Imports Newtonsoft.Json

Class GrupoEstatus
    Dim version As Decimal = 0.0
    Public Sub GeneraGrupoEstatusSAT(ByRef _cGrupoEstatusSAT As GrupoClass)
        Try
            With _cGrupoEstatusSAT
                .GrupoId = "6"
                .Nombre = "GRUPO DE ESTATUS"
                .Descripcion = "Contiene el estatus del comprobante en el repositorio del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .NoAlertas = "0"
                .NoRegistroSAT = "0"
                .NoInvalidos = "0"
                .NoValidaciones = "0"
                .NoValidos = "0"
                ._ErrorDesc = "False"
            End With
        Catch ex As Exception
            ' Se ignora
        End Try
    End Sub

    Public Sub GPO6_ValidaEstatus(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim RFC_Emisor As String = "",
            RFC_Receptor As String = "",
            Total As String = "",
            UUID As String = "",
            fechaFactura As Nullable(Of Date) = Nothing,
            fechaValidacion As Nullable(Of Date) = Nothing

        Try
            With _cValidacionSAT
                .ReglaId = "601"
                .Nombre = "Validación del estatus del comprobante en el SAT"
                .Descripcion = "Valida el estatus del comprobante que se encuentre en el repositorio del SAT."
                .BaseFundamento = "Código Fiscal de la Federación"
                .Fundamento = "Valida el estatus del comprobante que se encuentre en el repositorio del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            'dim oconsulta as new consultacfdiservice.consultacfdiservice
            'dim oacuse as new consultacfdiservice.acuse()

            If version = 4.0 Then
                RFC_Emisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                RFC_Receptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value
                Total = _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value
                fechaFactura = Convert.ToDateTime(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value)

                '' cfdi 3.3
            ElseIf version = 3.3 Then
                RFC_Emisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                RFC_Receptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value
                Total = _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value
                fechaFactura = Convert.ToDateTime(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value)
            Else
                RFC_Emisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc").Value
                RFC_Receptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("rfc").Value
                Total = _xmlDoc("Comprobante", _nmsp).Attributes("total").Value
            End If

            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital") Is Nothing Then
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
                _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el nodo TimbreFiscalDigital."
            Else
                fechaValidacion = Date.Now
                fechaFactura = fechaFactura.Value.AddHours(24)

                UUID = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", "http://www.sat.gob.mx/TimbreFiscalDigital").Attributes("UUID").Value()

                Dim data As New JsonAcuse()
                data.RFCEmisor = RFC_Emisor
                data.RFCReceptor = RFC_Receptor
                data.Total = Total
                data.UUID = UUID
                Dim jsonData = JsonConvert.SerializeObject(data)

                Dim url As String = ConfigurationManager.AppSettings("VigenciaSAT").ToString()
                Dim get_uri As String = String.Concat(url, "?consulta=", jsonData)
                Dim uri As New Uri(get_uri)
                Dim webClient As WebClient
                webClient = New WebClient()
                webClient.Headers.Add("Content-Type", "application/json")
                Dim response As Stream = webClient.OpenRead(uri)
                Dim streamReader As New IO.StreamReader(response)
                Dim resul = streamReader.ReadToEnd()
                Dim acuse = JsonConvert.DeserializeObject(Of AcuseSAT)(resul)
                streamReader.Close()

                If acuse.Estado = "Vigente" Then
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                    _cValidacionSAT.InfoResultado = "CFDI Vigente en el SAT"
                ElseIf acuse.Estado = "Cancelado" Then
                    _cValidacionSAT.EstadoId = "3"
                    _cValidacionSAT.Estado = _rAlerta
                    _cValidacionSAT.InfoResultado = "CFDI Cancelado en el SAT"
                ElseIf acuse.Estado = "No Encontrado" Then
                    If fechaFactura < fechaValidacion Then
                        _cValidacionSAT.EstadoId = "3"
                        _cValidacionSAT.Estado = _rAlerta
                        _cValidacionSAT.InfoResultado = "La factura fue emitida en un tiempo menor a 24 horas y aún no se ha reflejado en los servicios del SAT. Espere un día más para intentar de nuevo esta validación."
                    Else
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.InfoResultado = "CFDI No Encontrado en el SAT"
                    End If
                End If
            End If
        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            '_cValidacionSAT.ErrorDesc = "True"
        Finally
            RFC_Emisor = Nothing
            RFC_Receptor = Nothing
            Total = Nothing
            UUID = Nothing
            version = Nothing
        End Try
    End Sub

End Class
