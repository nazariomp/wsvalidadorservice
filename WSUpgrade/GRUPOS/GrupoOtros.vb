Imports System.Xml
Imports System.Data.SqlClient
Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales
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

    Public Sub GPO5_ValidaEncriptacionSelloTimbrado(ByRef _cValidacionOtros As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal pathCertifidado As String, ByVal version As Decimal)
        Dim strNoCertificado As String = ""
        Dim strCertificadoOriginal As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        'Dim objCert As New SelloDigital.SELLO.SAT.SelloSAT
        Dim strSello As String = ""
        Dim strSelloCFD As String = ""
        Dim strSelloSAT As String = ""
        Dim strCadenaOriginal As String = ""
        Dim strResultado As String = ""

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

            '' CFDI 4.0
            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre) Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido

                    'MODIFICACION ESQUEMA
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xsi:schemaLocation") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "El atributo xsi:schemaLocation dentro del timbre fiscal no existe y es requerido en el XML."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xsi:schemaLocation").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo xmlns:tfd dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xmlns:tfd") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "El atributo xmlns:tfd dentro del timbre fiscal no existe."
                    _cValidacionOtros.EstadoId = "3"
                    _cValidacionOtros.Estado = _rAlerta
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xmlns:tfd").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo xmlns:tfd dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "3"
                    _cValidacionOtros.Estado = _rAlerta

                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("NoCertificadoSAT") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("NoCertificadoSAT").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'noCertificadoSAT' dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloSAT") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'selloSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloSAT").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'selloSAT' dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                Else
                    Try
                        strSello = _xmlDoc("Comprobante", _nmsp).Attributes("Sello").Value
                        strSello = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSello = ""
                    End Try

                    Try
                        strSelloCFD = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloCFD").Value
                        strSelloCFD = Replace(strSelloCFD, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSelloCFD = ""
                    End Try

                    Try
                        strSelloSAT = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloSAT").Value
                        strSelloSAT = Replace(strSelloSAT, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSelloSAT = ""
                    End Try

                    If strSello <> strSelloCFD Then
                        _cValidacionOtros.InfoResultado = "El sello proporcionado en el comprobante es diferente al proporcionado dentro del timbre fiscal digital."
                        _cValidacionOtros.EstadoId = "2"
                        _cValidacionOtros.Estado = _rInvalido
                        Exit Sub
                    End If

                    Try
                        strNoCertificado = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("NoCertificadoSAT").Value
                    Catch ex As Exception
                        strNoCertificado = ""
                    End Try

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
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) >= CDate("2011-01-01") Then
                                _cValidacionOtros.EstadoId = "1"
                                _cValidacionOtros.Estado = _rValido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionOtros.EstadoId = "2"
                                _cValidacionOtros.Estado = _rInvalido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Enero-2011 para la digestion SHA1."
                            End If
                        ElseIf strResultado = "Sello con digestión SHA256" Then
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) >= CDate("2017-01-01") Then
                                _cValidacionOtros.EstadoId = "1"
                                _cValidacionOtros.Estado = _rValido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionOtros.EstadoId = "2"
                                _cValidacionOtros.Estado = _rInvalido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Julio-2017 para la digestion SHA256."
                            End If
                        ElseIf strResultado = "Sello con digestión MD5" Then
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) < CDate("2011-01-01") Then
                                _cValidacionOtros.EstadoId = "1"
                                _cValidacionOtros.Estado = _rValido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionOtros.EstadoId = "2"
                                _cValidacionOtros.Estado = _rInvalido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser menor a 1-Enero-2011 para la digestion MD5."
                            End If
                        ElseIf strResultado = "La digestión del sello no es la requerida por el SAT, verifique que el contenido de su comprobante no haya sido modificado. ( verificar caracteres especiales y acentos )" Then
                            _cValidacionOtros.EstadoId = "2"
                            _cValidacionOtros.Estado = _rInvalido
                            _cValidacionOtros.InfoResultado = strResultado
                        Else
                            _cValidacionOtros.EstadoId = "1"
                            _cValidacionOtros.Estado = _rValido
                            _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                        End If
                    End If
                End If

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre) Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido


                    'MODIFICACION ESQUEMA
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xsi:schemaLocation") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "El atributo xsi:schemaLocation dentro del timbre fiscal no existe y es requerido en el XML."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xsi:schemaLocation").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo xmlns:tfd dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xmlns:tfd") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "El atributo xmlns:tfd dentro del timbre fiscal no existe."
                    _cValidacionOtros.EstadoId = "3"
                    _cValidacionOtros.Estado = _rAlerta
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xmlns:tfd").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo xmlns:tfd dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "3"
                    _cValidacionOtros.Estado = _rAlerta

                    '..................................................................................................

                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("NoCertificadoSAT") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("NoCertificadoSAT").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'noCertificadoSAT' dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloSAT") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'selloSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloSAT").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'selloSAT' dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                Else


                    Try
                        strSello = _xmlDoc("Comprobante", _nmsp).Attributes("Sello").Value
                        strSello = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSello = ""
                    End Try
                    Try
                        strSelloCFD = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloCFD").Value
                        strSelloCFD = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSelloCFD = ""
                    End Try
                    Try
                        strSelloSAT = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("SelloSAT").Value
                        strSelloSAT = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSelloSAT = ""
                    End Try

                    If strSello <> strSelloCFD Then
                        _cValidacionOtros.InfoResultado = "El sello proporcionado en el comprobante es diferente al proporcionado dentro del timbre fiscal digital."
                        _cValidacionOtros.EstadoId = "2"
                        _cValidacionOtros.Estado = _rInvalido
                        Exit Sub
                    End If

                    Try
                        strNoCertificado = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("NoCertificadoSAT").Value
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
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) >= CDate("2011-01-01") Then
                                _cValidacionOtros.EstadoId = "1"
                                _cValidacionOtros.Estado = _rValido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionOtros.EstadoId = "2"
                                _cValidacionOtros.Estado = _rInvalido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Enero-2011 para la digestion SHA1."
                            End If
                        ElseIf strResultado = "Sello con digestión SHA256" Then
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) >= CDate("2017-01-01") Then
                                _cValidacionOtros.EstadoId = "1"
                                _cValidacionOtros.Estado = _rValido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionOtros.EstadoId = "2"
                                _cValidacionOtros.Estado = _rInvalido
                                _cValidacionOtros.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Julio-2017 para la digestion SHA256."
                            End If
                        ElseIf strResultado = "Sello con digestión MD5" Then
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) < CDate("2011-01-01") Then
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


                ''CFDI 3.2
            Else
                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre) Is Nothing Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificadoSAT' dentro del timbre fiscal."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido


                    'MODIFICACION ESQUEMA
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xsi:schemaLocation") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "El atributo xsi:schemaLocation dentro del timbre fiscal no existe y es requerido en el XML."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xsi:schemaLocation").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo xmlns:tfd dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "2"
                    _cValidacionOtros.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xmlns:tfd") Is Nothing Then
                    _cValidacionOtros.InfoResultado = "El atributo xmlns:tfd dentro del timbre fiscal no existe y es requerido en el XML."
                    _cValidacionOtros.EstadoId = "3"
                    _cValidacionOtros.Estado = _rAlerta
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("xmlns:tfd").Value.ToString.Trim = "" Then
                    _cValidacionOtros.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo xmlns:tfd dentro del timbre fiscal se encuentra vacío."
                    _cValidacionOtros.EstadoId = "3"
                    _cValidacionOtros.Estado = _rAlerta

                    '..................................................................................................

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
                        strSello = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSello = ""
                    End Try
                    Try
                        strSelloCFD = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("selloCFD").Value
                        strSelloCFD = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSelloCFD = ""
                    End Try
                    Try
                        strSelloSAT = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("selloSAT").Value
                        strSelloSAT = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSelloSAT = ""
                    End Try

                    If strSello <> strSelloCFD Then
                        _cValidacionOtros.InfoResultado = "El sello proporcionado en el comprobante es diferente al proporcionado dentro del timbre fiscal digital."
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
            End If

        Catch ex As Exception
            _cValidacionOtros.ErrorDesc = "True"
            _cValidacionOtros.EstadoId = "3"
            _cValidacionOtros.Estado = _rAlerta
            _cValidacionOtros.InfoResultado = _strErrorDefault
            _cValidacionOtros.InfoTecnica = ex.ToString
        Finally
            strNoCertificado = Nothing
            strCertificadoOriginal = Nothing
            pathFtp = Nothing
            objCert = Nothing
            strSello = Nothing
            strSelloCFD = Nothing
            strSelloSAT = Nothing
            strCadenaOriginal = Nothing
            strResultado = Nothing
            version = Nothing

        End Try
    End Sub

    Public Sub GPO5_ValidaUsoCfdi(ByRef _cValidacionOtros As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try
            With _cValidacionOtros
                .ReglaId = "502"
                .Nombre = "Validación de la clave del uso que dará a esta factura el receptor del CFDI."
                .Descripcion = "Valida la clave del uso que dará a esta factura el receptor del CFDI, conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave del uso que dará a esta factura el receptor del CFDI, conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper

                Case "P"
                    If _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("UsoCFDI") Is Nothing Then
                        _cValidacionOtros.InfoResultado = "El comprobante no cuenta con el atributo 'UsoCFDI'."
                        _cValidacionOtros.EstadoId = "2"
                        _cValidacionOtros.Estado = _rInvalido
                    Else
                        ''Se establece el valor a buscar
                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("UsoCFDI").Value.ToString.Trim
                        Catch ex As Exception
                        End Try

                        If strClave <> "" Then
                            strResultado = ObtieneUsoCFDI(strClave)
                        End If

                        If strResultado = "" Then
                            _cValidacionOtros.InfoResultado = "El contenido del atributo UsoCFDI es inválido; no se encuentra en el catálogo del SAT."
                            _cValidacionOtros.Estado = _rInvalido
                            _cValidacionOtros.EstadoId = "2"
                        Else
                            _cValidacionOtros.InfoResultado = "El contenido del atributo UsoCFDI es válido y se encuentra en el catálogo del SAT."
                            _cValidacionOtros.Estado = _rValido
                            _cValidacionOtros.EstadoId = "1"
                        End If
                    End If

                Case "N"
                    If _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("UsoCFDI") Is Nothing Then
                        _cValidacionOtros.InfoResultado = "Se debe registrar la clave ""P01"" (Por definir) del catálogo c_UsoCFDI publicado en el Portal del SAT."
                        _cValidacionOtros.EstadoId = "2"
                        _cValidacionOtros.Estado = _rInvalido
                    Else
                        ''Se establece el valor a buscar
                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("UsoCFDI").Value.Trim
                        Catch ex As Exception
                        End Try

                        If strClave = "P01" Then
                            _cValidacionOtros.InfoResultado = "El contenido del atributo UsoCFDI es válido y se encuentra en el catálogo del SAT."
                            _cValidacionOtros.Estado = _rValido
                            _cValidacionOtros.EstadoId = "1"
                        Else
                            _cValidacionOtros.InfoResultado = "Se debe registrar la clave ""P01"" (Por definir) del catálogo c_UsoCFDI publicado en el Portal del SAT."
                            _cValidacionOtros.Estado = _rInvalido
                            _cValidacionOtros.EstadoId = "2"
                        End If
                    End If
            End Select


        Catch ex As Exception
            _cValidacionOtros.EstadoId = "3"
            _cValidacionOtros.Estado = _rAlerta
            _cValidacionOtros.InfoResultado = _strErrorDefault
            _cValidacionOtros.InfoTecnica = ex.ToString
            _cValidacionOtros.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO5_ValidaClaveProducto(ByRef cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As String, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)
        Dim strResultado As String = "", _
          strClave As String = "", _
        strClaveProducto As String = ""

        Try
            With cValidacion
                .ReglaId = "503"
                .Nombre = "Validación de la clave del producto o del servicio amparado por el presente concepto."
                .Descripcion = "Valida que la clave del producto o del servicio amparado por el presente concepto se encuentre en el catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para expresar la clave del producto o del servicio amparado por el presente concepto. Deben utilizar las claves del catálogo de productos y servicios publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                strClaveProducto = _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("ClaveProdServ").Value.Trim
            Catch ex As Exception
            End Try

            Select Case tipoComprobante.ToUpper
                Case "E", "I"

                    ''Se establece el valor a buscar
                    If Not strClaveProducto Is Nothing Then

                        If strClaveProducto <> "" Then
                            strResultado = ObtieneClaveProducto(strClaveProducto)
                        End If

                        If strResultado = "" Then
                            cValidacion.InfoResultado = "El contenido del atributo ClaveProdServ es inválido; no se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo ClaveProdServ es válido y se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo ClaveProdServ es requerido."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If

                Case "N"

                    If Not _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("ClaveProdServ") Is Nothing Then

                        Try
                            strClaveProducto = _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("ClaveProdServ").Value.Trim
                        Catch ex As Exception
                        End Try

                        If strClaveProducto = "84111505" Then
                            cValidacion.InfoResultado = "El contenido del atributo ClaveProdServ es válido y se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo ClaveProdServ es inválido; no se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo ClaveProdServ es requerido."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If

            End Select


        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
            strClaveProducto = Nothing
        End Try

    End Sub

    Public Sub GPO5_ValidaClaveUnidad(ByRef cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef version As String, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)
        Dim strResultado As String = "", _
          strClave As String = ""
        Dim varConceptos As XmlNodeList

        Try
            Select Case tipoComprobante.ToUpper
                Case "E", "I"
                    varConceptos = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Conceptos/cfdi:Concepto", vManager)

                    For Each _concepto In varConceptos
                        With cValidacion
                            .ReglaId = "504"
                            .Nombre = "Validación de la clave de unidad de medida estandarizada aplicable para la cantidad expresada en el concepto."
                            .Descripcion = "Valida que la clave de unidad de medida estandarizada aplicable para la cantidad expresada en el concepto se encuentre en el catálogo publicado en el portal del SAT."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Atributo requerido para precisar la clave de unidad de medida estandarizada aplicable para la cantidad expresada en el concepto. Deben utilizar las claves del catálogo de productos y servicios publicado en el portal del SAT."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        ''Se establece el valor a buscar
                        If Not _concepto.Attributes("ClaveUnidad").Value Is Nothing Then

                            Try
                                strClave = _concepto.Attributes("ClaveUnidad").Value.ToString.Trim
                            Catch ex As Exception
                                strClave = ""
                            End Try

                            If strClave <> "" Then
                                strResultado = ObtieneUnidad(strClave)
                            Else
                                strResultado = ""
                            End If

                            If strResultado = "" Then
                                cValidacion.InfoResultado = "La ClaveUnidad" & strClave & " es inválida, no se encuentra en el catálogo del SAT."
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo ClaveUnidad es válido y se encuentra en el catálogo del SAT."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo ClaveUnidad es requerido."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Next

                Case "P", "N"

                    With cValidacion
                        .ReglaId = "504"
                        .Nombre = "Validación de la clave de unidad de medida estandarizada aplicable para la cantidad expresada en el concepto."
                        .Descripcion = "Valida que la clave de unidad de medida estandarizada aplicable para la cantidad expresada en el concepto se encuentre en el catálogo publicado en el portal del SAT."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Atributo requerido para precisar la clave de unidad de medida estandarizada aplicable para la cantidad expresada en el concepto. Deben utilizar las claves del catálogo de productos y servicios publicado en el portal del SAT."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    If Not _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("ClaveUnidad") Is Nothing Then

                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("ClaveUnidad").Value
                        Catch ex As Exception
                        End Try

                        If strClave.Trim.ToUpper = "ACT" Then
                            cValidacion.InfoResultado = "El contenido del atributo ClaveUnidad es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        Else
                            cValidacion.InfoResultado = "La ClaveUnidad es inválida. Se debe registrar el valor ""ACT""."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo ClaveUnidad es requerido. Se debe registrar el valor ""ACT""."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If

            End Select

        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
            varConceptos = Nothing
        End Try
    End Sub

    Public Sub GPO5_ValidaConceptosNoIdentificacion(ByRef cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As String, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)

        Try

            With cValidacion
                .ReglaId = "505"
                .Nombre = "Validación de que el atributo NoIdetificacion."
                .Descripcion = "Validación de que el atributo NoIdetificacion"
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Conforme a la guía de llenado de comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper

                Case "P", "N"

                    If Not _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("NoIdentificacion") Is Nothing Then
                        cValidacion.InfoResultado = "Este campo no debe existir."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    Else
                        cValidacion.InfoResultado = "El contenido del atributo NoIdentificacion es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    End If

            End Select

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO5_ValidaConceptosValorUnitario(cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, version As String, tipoComprobante As String, _vManager As XmlNamespaceManager)
        Dim strValorUnitario As Decimal = 0

        Select Case tipoComprobante.ToUpper

            Case "P"

                Try
                    With cValidacion
                        .ReglaId = "506"
                        .Nombre = "Validación de que el atributo ValorUnitario tenga el valor de 0."
                        .Descripcion = "Este campo debe regitrar el valor de 0."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Conforme a la guía de llenado de comprobante al que se incorpore el complemento para recepción de pagos. El atriibuto ValorUnitario debe registrar el valor de 0."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("ValorUnitario") Is Nothing Then

                        Try
                            strValorUnitario = _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("ValorUnitario").Value
                        Catch ex As Exception
                        End Try

                        If strValorUnitario = 0 Then
                            cValidacion.InfoResultado = "El contenido del atributo ValorUnitario es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"

                        Else
                            cValidacion.InfoResultado = "Este campo debe regitrar el valor de 0."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "Este campo debe regitrar el valor de 0."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Catch ex As Exception
                    cValidacion.EstadoId = "2"
                    cValidacion.Estado = _rInvalido
                    cValidacion.InfoResultado = _strErrorDefault
                    cValidacion.InfoTecnica = ex.ToString
                    cValidacion.ErrorDesc = "True"
                Finally
                    strValorUnitario = Nothing
                End Try

            Case "N"

                Dim _totalPercepciones As Decimal = 0
                Dim _totalOtrosPagos As Decimal = 0
                Dim nmsp_Nominas As String = "http://www.sat.gob.mx/nomina12"

                Try
                    With cValidacion
                        .ReglaId = "506"
                        .Nombre = "Validación de que el atributo ValorUnitario"
                        .Descripcion = "Se debe registrar la suma de los campos TotalPercepciones más TotalOtrosPagos del Complemento Nómina."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Se debe registrar la suma de los campos TotalPercepciones más TotalOtrosPagos del Complemento Nómina."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("ValorUnitario") Is Nothing Then

                        Try
                            strValorUnitario = _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("ValorUnitario").Value
                        Catch ex As Exception
                        End Try

                        Try
                            _totalPercepciones = _xmlDoc("Comprobante", _ns_cfd).Item("Complemento", _ns_cfd).Item("Nomina", nmsp_Nominas).Attributes("TotalPercepciones").Value
                        Catch ex As Exception
                        End Try

                        Try
                            _totalOtrosPagos = _xmlDoc("Comprobante", _ns_cfd).Item("Complemento", _ns_cfd).Item("Nomina", nmsp_Nominas).Attributes("TotalOtrosPagos").Value
                        Catch ex As Exception
                        End Try

                        If strValorUnitario = _totalPercepciones + _totalOtrosPagos Then
                            cValidacion.InfoResultado = "El contenido del atributo ValorUnitario es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        Else
                            cValidacion.InfoResultado = "El ValorUnitario no con concuerda con la suma de los campos TotalPercepciones más TotalOtrosPagos."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El ValorUnitario es requerido."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Catch ex As Exception
                    cValidacion.EstadoId = "2"
                    cValidacion.Estado = _rInvalido
                    cValidacion.InfoResultado = _strErrorDefault
                    cValidacion.InfoTecnica = ex.ToString
                    cValidacion.ErrorDesc = "True"
                Finally
                    strValorUnitario = Nothing
                    nmsp_Nominas = Nothing
                    _totalPercepciones = Nothing
                    _totalOtrosPagos = Nothing
                End Try

        End Select

    End Sub

    Sub GPO5_ValidaConceptosImporte(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, tipoComprobante As String, _vManager As XmlNamespaceManager)
        Dim strImporte As Decimal = 0

        Select Case tipoComprobante.ToUpper

            Case "P"

                Try
                    With _cValidacion
                        .ReglaId = "507"
                        .Nombre = "Validación de que el atributo Importe tenga el valor de 0."
                        .Descripcion = "Este campo debe regitrar el valor de 0."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Conforme a la guía de llenado de comprobante al que se incorpore el complemento para recepción de pagos. El atriibuto Importe debe registrar el valor de 0."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("Importe") Is Nothing Then
                        Try
                            strImporte = _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("Importe").Value
                        Catch ex As Exception
                        End Try

                        If strImporte = 0 Then
                            _cValidacion.InfoResultado = "El contenido del atributo Importe es válido."
                            _cValidacion.Estado = _rValido
                            _cValidacion.EstadoId = "1"
                        Else
                            _cValidacion.InfoResultado = "El Importe es inválido. Se debe registrar 0."
                            _cValidacion.Estado = _rInvalido
                            _cValidacion.EstadoId = "2"
                        End If
                    Else
                        _cValidacion.InfoResultado = "El Importe es inválido. Se debe registrar 0."
                        _cValidacion.Estado = _rInvalido
                        _cValidacion.EstadoId = "2"
                    End If
                Catch ex As Exception
                    _cValidacion.EstadoId = "2"
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.InfoResultado = _strErrorDefault
                    _cValidacion.InfoTecnica = ex.ToString
                    _cValidacion.ErrorDesc = "True"
                Finally
                    strImporte = Nothing
                End Try

            Case "N"

                Dim _totalPercepciones As Decimal = 0
                Dim _totalOtrosPagos As Decimal = 0
                Dim nmsp_Nominas As String = "http://www.sat.gob.mx/nomina12"

                Try
                    With _cValidacion
                        .ReglaId = "507"
                        .Nombre = "Validación de que el atributo Importe"
                        .Descripcion = "Se debe registrar la suma de los campos TotalPercepciones más TotalOtrosPagos del Complemento Nómina."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Se debe registrar la suma de los campos TotalPercepciones más TotalOtrosPagos del Complemento Nómina."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("Importe") Is Nothing Then

                        Try
                            strImporte = _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("Importe").Value
                        Catch ex As Exception
                        End Try

                        Try
                            _totalPercepciones = _xmlDoc("Comprobante", _ns_cfd).Item("Complemento", _ns_cfd).Item("Nomina", nmsp_Nominas).Attributes("TotalPercepciones").Value
                        Catch ex As Exception
                        End Try

                        Try
                            _totalOtrosPagos = _xmlDoc("Comprobante", _ns_cfd).Item("Complemento", _ns_cfd).Item("Nomina", nmsp_Nominas).Attributes("TotalOtrosPagos").Value
                        Catch ex As Exception
                        End Try

                        If strImporte = _totalPercepciones + _totalOtrosPagos Then
                            _cValidacion.InfoResultado = "El contenido del atributo Importe es válido."
                            _cValidacion.Estado = _rValido
                            _cValidacion.EstadoId = "1"
                        Else
                            _cValidacion.InfoResultado = "El Importe no con concuerda con la suma de los campos TotalPercepciones más TotalOtrosPagos."
                            _cValidacion.Estado = _rInvalido
                            _cValidacion.EstadoId = "2"
                        End If
                    Else
                        _cValidacion.InfoResultado = "El Importe es requerido."
                        _cValidacion.Estado = _rInvalido
                        _cValidacion.EstadoId = "2"
                    End If
                Catch ex As Exception
                    _cValidacion.EstadoId = "2"
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.InfoResultado = _strErrorDefault
                    _cValidacion.InfoTecnica = ex.ToString
                    _cValidacion.ErrorDesc = "True"
                Finally
                    strImporte = Nothing
                    nmsp_Nominas = Nothing
                    _totalPercepciones = Nothing
                    _totalOtrosPagos = Nothing
                End Try

        End Select

    End Sub

    Sub GPO5_ValidaConceptosDescuento(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, tipoComprobante As String, _vManager As XmlNamespaceManager)

        Select Case tipoComprobante.ToUpper

            Case "P"

                Try
                    With _cValidacion
                        .ReglaId = "508"
                        .Nombre = "Validación de que el campo Descuento no debe existir."
                        .Descripcion = "Este campo debe existir."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Conforme a la guía de llenado el campo Descuento no debe existir."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("Descuento") Is Nothing Then
                        _cValidacion.InfoResultado = "El atributo Descuento es inválido. No debe existir."
                        _cValidacion.Estado = _rInvalido
                        _cValidacion.EstadoId = "2"
                    Else
                        _cValidacion.InfoResultado = "El atributo Descuento es válido. No debe existir."
                        _cValidacion.Estado = _rValido
                        _cValidacion.EstadoId = "1"
                    End If
                Catch ex As Exception
                    _cValidacion.EstadoId = "2"
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.InfoResultado = _strErrorDefault
                    _cValidacion.InfoTecnica = ex.ToString
                    _cValidacion.ErrorDesc = "True"
                End Try

            Case "N"

                Dim strTotalDeducciones As Decimal = 0
                Dim _descuento As Decimal = 0
                Dim nmsp_Nominas As String = "http://www.sat.gob.mx/nomina12"

                Try
                    With _cValidacion
                        .ReglaId = "508"
                        .Nombre = "Validación de que el atributo Descuento"
                        .Descripcion = " Se debe registrar el valor del campoTotalDeducciones."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = " Se debe registrar el valor del campoTotalDeducciones."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("Descuento") Is Nothing Then

                        Try
                            _descuento = _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Attributes("Descuento").Value
                        Catch ex As Exception
                        End Try

                        Try
                            strTotalDeducciones = _xmlDoc("Comprobante", _ns_cfd).Item("Complemento", _ns_cfd).Item("Nomina", nmsp_Nominas).Attributes("TotalDeducciones").Value
                        Catch ex As Exception
                        End Try

                        If _descuento = strTotalDeducciones Then
                            _cValidacion.InfoResultado = "El contenido del atributo Descuento es válido."
                            _cValidacion.Estado = _rValido
                            _cValidacion.EstadoId = "1"
                        Else
                            _cValidacion.InfoResultado = "El atributo Descuento no con concuerda con el atributo Totaldeduciones del nodo Nomina."
                            _cValidacion.Estado = _rInvalido
                            _cValidacion.EstadoId = "2"
                        End If
                    Else
                        _cValidacion.InfoResultado = "El atributo Descuento es válido."
                        _cValidacion.Estado = _rValido
                        _cValidacion.EstadoId = "1"
                    End If
                Catch ex As Exception
                    _cValidacion.EstadoId = "2"
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.InfoResultado = _strErrorDefault
                    _cValidacion.InfoTecnica = ex.ToString
                    _cValidacion.ErrorDesc = "True"
                Finally
                    strTotalDeducciones = Nothing
                    nmsp_Nominas = Nothing
                    _descuento = Nothing
                End Try

        End Select

    End Sub

    Public Sub GPO5_ValidaPagosConceptosClaveProdServ(ByRef cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As String, ByRef vManager As XmlNamespaceManager)
        Dim strClaveProducto As String = ""

        Try
            With cValidacion
                .ReglaId = "509"
                .Nombre = "Validación de la clave del producto o del servicio amparado por el presente concepto."
                .Descripcion = "Valida que la clave del producto o del servicio amparado por el presente concepto se encuentre en el catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para expresar la clave del producto o del servicio amparado por el presente concepto. Deben utilizar las claves del catálogo de productos y servicios publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("ClaveProdServ") Is Nothing Then

                ''Se establece el valor a buscar
                Try
                    strClaveProducto = _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).Item("Concepto", _nmsp).Attributes("ClaveProdServ").Value
                Catch ex As Exception
                    strClaveProducto = ""
                End Try

                If strClaveProducto.Trim.ToString = "84111506" Then
                    cValidacion.InfoResultado = "El contenido del atributo ClaveProdServ es válido y se encuentra en el catálogo del SAT."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El contenido del atributo ClaveProdServ es inválido; no se encuentra en el catálogo del SAT. Se debe registrar el valor ""84111506""."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El contenido del atributo ClaveProdServ es inválido; no se encuentra en el catálogo del SAT. Se debe registrar el valor ""84111506""."
                cValidacion.Estado = _rInvalido
                cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strClaveProducto = Nothing
        End Try
    End Sub

    Sub GPO5_ValidaConceptosCantidad(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, version As Decimal, ByVal tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim strCantidad As String = ""

        Try
            With cValidacion
                .ReglaId = "510"
                .Nombre = "Validación de la clave del producto o del servicio amparado por el presente concepto."
                .Descripcion = "Valida que la clave del producto o del servicio amparado por el presente concepto se encuentre en el catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para expresar la clave del producto o del servicio amparado por el presente concepto. Deben utilizar las claves del catálogo de productos y servicios publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper

                Case "P", "N"

                    If Not xmlDoc("Comprobante", ns_cfd).Item("Conceptos", ns_cfd).Item("Concepto", ns_cfd).Attributes("Cantidad") Is Nothing Then

                        ''Se establece el valor a buscar
                        Try
                            strCantidad = xmlDoc("Comprobante", ns_cfd).Item("Conceptos", ns_cfd).Item("Concepto", ns_cfd).Attributes("Cantidad").Value
                        Catch ex As Exception
                        End Try

                        If Convert.ToDecimal(strCantidad) = 1.0 Then
                            cValidacion.InfoResultado = "El contenido del atributo Cantidad es válido"
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo Cantidad es inválido. Se debe registrar el valor '1'."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El contenido del atributo Cantidad es inválido. Se debe registrar el valor '1'."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If

            End Select

        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strCantidad = Nothing
        End Try
    End Sub

    Sub GPO5_ValidaConceptosUnidad(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)

        Try
            With cValidacion
                .ReglaId = "511"
                .Nombre = "Validación del atributo unidad."
                .Descripcion = "Valida que este campo no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este campo no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper

                Case "P", "N"

                    If Not xmlDoc("Comprobante", ns_cfd).Item("Conceptos", ns_cfd).Item("Concepto", ns_cfd).Attributes("Unidad") Is Nothing Then
                        cValidacion.InfoResultado = "La Unidad es inválida. Este campo no debe existir."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    Else
                        cValidacion.InfoResultado = "Este campo no debe existir."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    End If

            End Select

        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO5_ValidaConceptosDescripcion(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, version As Decimal, ByVal tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim strDescripcion As String = ""

        Select Case tipoComprobante.ToUpper

            Case "P"

                Try
                    With cValidacion
                        .ReglaId = "512"
                        .Nombre = "Validación el atributo Descripcion."
                        .Descripcion = "Valida que el valor del atributo registre el valor ""Pago""."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Se debe registrar el valor ""Pago""."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    If Not xmlDoc("Comprobante", ns_cfd).Item("Conceptos", ns_cfd).Item("Concepto", ns_cfd).Attributes("Descripcion") Is Nothing Then

                        Try
                            strDescripcion = xmlDoc("Comprobante", ns_cfd).Item("Conceptos", ns_cfd).Item("Concepto", ns_cfd).Attributes("Descripcion").Value.Trim
                        Catch ex As Exception
                            strDescripcion = ""
                        End Try

                        If Match.Equals(strDescripcion, "Pago") Then
                            cValidacion.InfoResultado = "El contenido del atributo Descripcion es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        ElseIf Match.Equals(strDescripcion.ToUpper, "PAGO") Then
                            cValidacion.InfoResultado = "El contenido del atributo Descripcion debe registrar el valor ""Pago"" como establece la guía de llenado del SAT."
                            cValidacion.Estado = _rAlerta
                            cValidacion.EstadoId = "3"
                        Else
                            cValidacion.InfoResultado = "La Descripción es inválida. Se debe registrar el valor ""Pago""."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo Descripción es requerido."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If

                Catch ex As Exception
                    cValidacion.EstadoId = "3"
                    cValidacion.Estado = _rAlerta
                    cValidacion.InfoResultado = _strErrorDefault
                    cValidacion.InfoTecnica = ex.ToString
                    cValidacion.ErrorDesc = "True"
                Finally
                    strDescripcion = Nothing
                End Try

            Case "N"

                Try
                    With cValidacion
                        .ReglaId = "512"
                        .Nombre = "Validación el atributo Descripcion."
                        .Descripcion = "Valida que el valor del atributo registre el valor ""Pago de nómina""."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Se debe registrar el valor ""Pago de nómina""."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    If Not xmlDoc("Comprobante", ns_cfd).Item("Conceptos", ns_cfd).Item("Concepto", ns_cfd).Attributes("Descripcion") Is Nothing Then

                        Try
                            strDescripcion = xmlDoc("Comprobante", ns_cfd).Item("Conceptos", ns_cfd).Item("Concepto", ns_cfd).Attributes("Descripcion").Value.Trim
                        Catch ex As Exception
                            strDescripcion = ""
                        End Try

                        If Match.Equals(strDescripcion, "Pago de nómina") Then
                            cValidacion.InfoResultado = "El contenido del atributo Descripcion es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        ElseIf Match.Equals(strDescripcion.ToUpper, "PAGO DE NOMINA") Or Match.Equals(strDescripcion, "PAGO DE NÓMINA") Then
                            cValidacion.InfoResultado = "El contenido del atributo Descripcion debe registrar el valor ""Pago de nómina"" como establece la guía de llenado del SAT."
                            cValidacion.Estado = _rAlerta
                            cValidacion.EstadoId = "3"
                        Else
                            cValidacion.InfoResultado = "La Descripción es inválida. Se debe registrar el valor ""Pago de nómina""."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo Descripción es requerido."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If

                Catch ex As Exception
                    cValidacion.EstadoId = "3"
                    cValidacion.Estado = _rAlerta
                    cValidacion.InfoResultado = _strErrorDefault
                    cValidacion.InfoTecnica = ex.ToString
                    cValidacion.ErrorDesc = "True"
                Finally
                    strDescripcion = Nothing
                End Try

        End Select


    End Sub

    Public Sub GPO5_ValidaObjetoImp(ByRef cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef version As String, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager, ByVal _version As Decimal)
        Dim strResultado As String = "", _
          strObjetoImp As String = ""
        Dim varConceptos As XmlNodeList

        Try
            varConceptos = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Conceptos/cfdi:Concepto", vManager)

            If _version = 4.0 Then
                Select Case tipoComprobante.ToUpper
                    Case "E", "I"
                        For Each _concepto In varConceptos
                            With cValidacion
                                .ReglaId = "513"
                                .Nombre = "Validación del atributo ObjetoImp del concepto."
                                .Descripcion = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                                .BaseFundamento = _FundamentoDefault
                                .Fundamento = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                                .Estado = "Sin Validar"
                                .EstadoId = "0"
                                .InfoTecnica = ""
                                .InfoResultado = ""
                                .ErrorDesc = "False"
                            End With

                            ''Se establece el valor a buscar
                            If Not _concepto.Attributes("ObjetoImp").Value Is Nothing Then
                                strObjetoImp = _concepto.Attributes("ObjetoImp").Value.Trim()
                                If GetConceptoObjetoImp(strObjetoImp) Then
                                    cValidacion.InfoResultado = "El atributo ObjetoImp " & strObjetoImp & " es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El atributo ObjetoImp " & strObjetoImp & " es inválida, no se encuentra en el catálogo c_ObjetoImp del SAT."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            Else
                                cValidacion.InfoResultado = "El atributo ObjetoImp es requerido."
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            End If
                        Next

                    Case "P", "N"
                        With cValidacion
                            .ReglaId = "513"
                            .Nombre = "Validación del atributo ObjetoImp del concepto."
                            .Descripcion = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        ''Se establece el valor a buscar
                        For Each _concepto In varConceptos
                            With cValidacion
                                .ReglaId = "513"
                                .Nombre = "Validación del atributo ObjetoImp del concepto."
                                .Descripcion = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                                .BaseFundamento = _FundamentoDefault
                                .Fundamento = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                                .Estado = "Sin Validar"
                                .EstadoId = "0"
                                .InfoTecnica = ""
                                .InfoResultado = ""
                                .ErrorDesc = "False"
                            End With

                            ''Se establece el valor a buscar
                            If Not _concepto.Attributes("ObjetoImp").Value Is Nothing Then
                                strObjetoImp = _concepto.Attributes("ObjetoImp").Value.Trim()
                                If GetConceptoObjetoImp(strObjetoImp) Then
                                    cValidacion.InfoResultado = "El atributo ObjetoImp " & strObjetoImp & " es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El atributo ObjetoImp " & strObjetoImp & " es inválida, no se encuentra en el catálogo c_ObjetoImp del SAT."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            Else
                                cValidacion.InfoResultado = "El atributo ObjetoImp es requerido."
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            End If
                        Next
                End Select
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strObjetoImp = Nothing
            varConceptos = Nothing
        End Try
    End Sub

End Class
