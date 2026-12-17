Imports System.Xml
Imports System.Data.SqlClient
Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales
Imports System.IO

Class GrupoOtros

    Private nmsp_timbre As String = "http://www.sat.gob.mx/TimbreFiscalDigital"

    Public Sub GeneraGrupoOtros(ByRef _cGrupoOtros As GrupoClass)
        Try
            With _cGrupoOtros
                .GrupoId = "5"
                .Nombre = "GRUPO DE OTRAS VALIDACIONES"
                .Descripcion = "Contiene las validaciones extra que se realizan sobre el comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .NoAlertas = "0"
                .NoInvalidos = "0"
                .NoValidaciones = "0"
                .NoValidos = "0"
                ._ErrorDesc = "False"
            End With
        Catch ex As Exception
            ' Se ignora
        End Try
    End Sub

    Public Sub GPO5_ValidaEncriptacionSelloTimbrado(ByRef _cValidacionOtros As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal pathCertifidado As String)
        Dim strNoCertificado As String = ""
        Dim strCertificadoOriginal As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        Dim strSello As String = ""
        Dim strSelloCFD As String = ""
        Dim strSelloSAT As String = ""
        Dim strCadenaOriginal As String = ""
        Dim strResultado As String = ""
        Dim version As Decimal = 0.0

        Try
            With _cValidacionOtros
                .ReglaId = "501"
                .Nombre = "Validación de la encriptación del Sello del Timbre Fiscal"
                .Descripcion = "Valida que la encriptación del sello del timbre fiscal se haya realizado según los algoritmos especificados por el SAT en el Anexo 20."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para contener el sello digital del Timbre Fiscal Digital, al que hacen referencia las reglas de resolución miscelánea aplicable. El sello deberá ser expresado cómo una cadena de texto en formato Base 64."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            version = GetVersion(_xmlDoc)

            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) Is Nothing Then
                _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                _cValidacionOtros.EstadoId = "2"
                _cValidacionOtros.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre) Is Nothing Then
                _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                _cValidacionOtros.EstadoId = "2"
                _cValidacionOtros.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("noCertificadoSAT") Is Nothing Then
                _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                _cValidacionOtros.EstadoId = "2"
                _cValidacionOtros.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("noCertificadoSAT").Value.ToString.Trim = "" Then
                _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'noCertificadoSAT' dentro del timbre fiscal se encuentra vacío."
                _cValidacionOtros.EstadoId = "2"
                _cValidacionOtros.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("selloSAT") Is Nothing Then
                _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'selloSAT' dentro del timbre fiscal."
                _cValidacionOtros.EstadoId = "2"
                _cValidacionOtros.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("selloSAT").Value.ToString.Trim = "" Then
                _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'selloSAT' dentro del timbre fiscal se encuentra vacío."
                _cValidacionOtros.EstadoId = "2"
                _cValidacionOtros.Estado = _rInvalido
            Else

                Try
                    strSello = _xmlDoc("Comprobante", _nmsp).Attributes("sello").Value
                Catch ex As Exception
                    strSello = ""
                End Try
                Try
                    strSelloCFD = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("selloCFD").Value
                Catch ex As Exception
                    strSelloCFD = ""
                End Try
                Try
                    strSelloSAT = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("selloSAT").Value
                Catch ex As Exception
                    strSelloSAT = ""
                End Try

                If strSello <> strSelloCFD Then
                    _cValidacionOtros.InfoResultado = "El sello proporcionado en el comprobante es diferentes al proporcionado dentro del timbre fiscal digital."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                    Exit Sub
                End If

                Try
                    strNoCertificado = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("noCertificadoSAT").Value
                Catch ex As Exception
                    strNoCertificado = ""
                End Try

                'pathFtp = "ftp://ftp2.sat.gob.mx/Certificados/FEA/" & obtienePathFTPCertificadosSAT(strNoCertificado) & strNoCertificado & ".cer"
                pathFtp = "https://rdc.sat.gob.mx/rccf/" & obtienePathFTPCertificadosSAT(strNoCertificado) & strNoCertificado & ".cer"
                If File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                    VerirficaFileSize(pathCertifidado & "\" & strNoCertificado & ".cer")
                End If

                If Not File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                    Try
                        Download(pathFtp, pathCertifidado & "\" & strNoCertificado & ".cer")
                    Catch ex As Exception

                    End Try
                End If


                If File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                    strCertificadoOriginal = objCert.GeneraCertificado(pathCertifidado & "\" & strNoCertificado & ".cer")
                    strCertificadoOriginal = formatearCertificado(strCertificadoOriginal)
                End If


                If strCertificadoOriginal Is Nothing OrElse strCertificadoOriginal.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se pudo descargar el sello digital del timbrador (PAC)."
                    _cValidacionOtros.EstadoId = "3"
                    _cValidacionOtros.Estado = _rAlerta
                Else
                    strCadenaOriginal = GeneraCadenaOriginal(_xmlDoc.InnerXml, version)
                    strResultado = ValidaSelloDigital(strSelloSAT, strCertificadoOriginal, strCadenaOriginal, strNoCertificado)

                    If strResultado = "Sello con digestión SHA1" Then
                        If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value) >= CDate("2011-01-01") Then
                            _cValidacionOtros.EstadoId = "1"
                            _cValidacionOtros.Estado = _rValido
                            _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                        Else
                            _cValidacionOtros.EstadoId = "2"
                            _cValidacionOtros.Estado = _rInvalido
                            _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Enero-2011 para la digestion SHA1."
                        End If
                    ElseIf strResultado = "Sello con digestión MD5" Then
                        If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value) < CDate("2011-01-01") Then
                            _cValidacionOtros.EstadoId = "1"
                            _cValidacionOtros.Estado = _rValido
                            _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                        Else
                            _cValidacionOtros.EstadoId = "2"
                            _cValidacionOtros.Estado = _rInvalido
                            _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser menor a 1-Enero-2011 para la digestion MD5."
                        End If
                    Else
                        _cValidacionOtros.EstadoId = "1"
                        _cValidacionOtros.Estado = _rValido
                        _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                    End If
                End If
            End If

        Catch ex As Exception
            _cValidacionOtros.ErrorDesc = "True"
            _cValidacionOtros.EstadoId = "3"
            _cValidacionOtros.Estado = _rAlerta
            _cValidacionOtros.InfoResultado = _strErrorDefault
            _cValidacionOtros.InfoTecnica = ex.ToString
        End Try
    End Sub

End Class
