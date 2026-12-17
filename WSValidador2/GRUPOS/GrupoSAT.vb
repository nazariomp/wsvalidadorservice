Imports System.Xml
Imports System.Data.SqlClient
Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales
Imports System.IO
Imports System.Globalization
Imports System.Threading

Class GrupoSAT

    Public Sub GeneraGrupoSAT(ByRef _cGrupoSAT As GrupoClass)
        Try
            With _cGrupoSAT
                .GrupoId = "1"
                .Nombre = "GRUPO DE VALIDACION SAT"
                .Descripcion = "Contiene las validaciones que se realizan sobre la información que es verificada por Hacienda."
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

    Public Sub GPO1_ValidaFolio(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim strRFC As String = ""
        Dim strFolio As String = ""
        Dim strSerie As String = ""
        Dim intAnoAprobacion As Int64
        Dim intNoAprobacion As Int64
        Dim connectObj As SqlConnection
        Dim commandObj As SqlCommand
        Dim strResultado As String = ""
        Dim version As Decimal = 0.0


        Try
            With _cValidacionSAT
                .ReglaId = "101"
                .Nombre = "Validación de Vigencia de Serie y Folio"
                .Descripcion = "Valida que el folio y la serie fiscal se encuentren registrados dentro del listado oficial del SAT y tengan un estado vigente."
                .BaseFundamento = "Código Fiscal de la Federación"
                .Fundamento = "Para poder emitir un comprobante, deben utilizarse un folio y serie fiscal vigentes que se encuentren dentro del listado oficial del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            version = GetVersion(_xmlDoc)

            If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'rfc', por lo que la serie y folio no pueden ser validados."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
                Exit Sub
            ElseIf version >= 2.0 AndAlso version < 3.0 AndAlso _xmlDoc("Comprobante", _nmsp).Attributes("folio") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'folio', por lo que la serie y folio no pueden ser validados."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
                Exit Sub
                'ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("serie") Is Nothing Then
                '    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'serie', por lo que la serie y folio no pueden ser validados."
                '    _cValidacionSAT.EstadoId = "2"
                '    _cValidacionSAT.Estado = _rInvalido
                '    Exit Sub
            ElseIf version >= 2.0 AndAlso version < 3.0 AndAlso _xmlDoc("Comprobante", _nmsp).Attributes("anoAprobacion") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'anoAprobacion', por lo que la serie y folio no pueden ser validados."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
                Exit Sub
            ElseIf version >= 2.0 AndAlso version < 3.0 AndAlso _xmlDoc("Comprobante", _nmsp).Attributes("noAprobacion") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'noAprobacion', por lo que la serie y folio no pueden ser validados."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
                Exit Sub
            Else

                Try
                    strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc").Value
                Catch ex As Exception
                    strRFC = ""
                End Try

                Try
                    strFolio = _xmlDoc("Comprobante", _nmsp).Attributes("folio").Value
                Catch ex As Exception
                    strFolio = ""
                End Try

                Try
                    strSerie = _xmlDoc("Comprobante", _nmsp).Attributes("serie").Value
                Catch ex As Exception
                    strSerie = ""
                End Try

                Try
                    intAnoAprobacion = _xmlDoc("Comprobante", _nmsp).Attributes("anoAprobacion").Value
                Catch ex As Exception
                    intAnoAprobacion = ""
                End Try

                Try
                    intNoAprobacion = _xmlDoc("Comprobante", _nmsp).Attributes("noAprobacion").Value
                Catch ex As Exception
                    intNoAprobacion = ""
                End Try

                connectObj = New SqlConnection(_strConnection)
                connectObj.Open()

                commandObj = New SqlCommand("spValidaFolio", connectObj)
                commandObj.CommandType = CommandType.StoredProcedure
                commandObj.Parameters.Add("@RFC", SqlDbType.VarChar).Value = strRFC
                commandObj.Parameters.Add("@NoAprobacion", SqlDbType.Int).Value = intNoAprobacion
                commandObj.Parameters.Add("@AnoAprobacion", SqlDbType.SmallInt).Value = intAnoAprobacion
                commandObj.Parameters.Add("@Serie", SqlDbType.VarChar).Value = strSerie
                commandObj.Parameters.Add("@Folio", SqlDbType.VarChar).Value = strFolio
                strResultado = commandObj.ExecuteScalar()
                connectObj.Close()

                If strResultado.Trim.Length = 0 Then
                    _cValidacionSAT.InfoResultado = String.Format("La serie {0} y el folio {1} son válidos y se encuentran vigentes dentro del listado oficial del SAT.", strSerie, strFolio)
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                Else
                    _cValidacionSAT.InfoResultado = String.Format("La serie {0} y el folio {1} no son válidos o  se encuentran expirados dentro del listado oficial del SAT.", strSerie, strFolio)
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            If connectObj IsNot Nothing Then connectObj.Dispose()
        End Try
    End Sub

    Public Sub GPO1_ValidaRFCEmisor(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim strRFC As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "102"
                .Nombre = "Validación de R.F.C. del Emisor"
                .Descripcion = "Valida que el R.F.C. del emisor cumpla con la especificación proporcionada por el SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para la Clave del Registro Federal de Contribuyentes correspondiente al contribuyente emisor del comprobante sin guiones o espacios. 12 o 13 caracteres según el régimen fiscal."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'rfc' del Emisor."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            Else
                strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc").Value
                If ValidaRFC(strRFC) Then
                    _cValidacionSAT.InfoResultado = "El rfc " & strRFC & " es válido."
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                Else
                    _cValidacionSAT.InfoResultado = "El rfc " & strRFC & " no es válido."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                End If

            End If
        Catch ex As Exception
            _cValidacionSAT.ErrorDesc = "True"
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
        End Try
    End Sub

    Public Sub GPO1_ValidaRFCReceptor(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim strRFC As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "103"
                .Nombre = "Validación de R.F.C. del Receptor"
                .Descripcion = "Valida que el R.F.C. del receptor cumpla con la especificación proporcionada por el SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para la Clave del Registro Federal de Contribuyentes correspondiente al contribuyente receptor del comprobante sin guiones o espacios. 12 o 13 caracteres según el régimen fiscal."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("rfc") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'rfc' del Receptor."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            Else
                strRFC = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("rfc").Value
                If ValidaRFC(strRFC) Then
                    _cValidacionSAT.InfoResultado = "El rfc " & strRFC & " es válido."
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                Else
                    _cValidacionSAT.InfoResultado = "El rfc " & strRFC & " no es válido."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                End If

            End If
        Catch ex As Exception
            _cValidacionSAT.ErrorDesc = "True"
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
        End Try
    End Sub

    Public Sub GPO1_ValidaVersionPorFecha(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim version As Decimal = 0.0
        Dim fFechaFactura As Date

        Try
            With _cValidacionSAT
                .ReglaId = "104"
                .Nombre = "Validación de versión de Comprobante"
                .Descripcion = "Valida que la versión del comprobante sea correcta para la fecha de emisión del comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Para fechas posteriores al 1-Julio-2012 la versión de CFD debe ser 2.2 y para CFDI 3.2"
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            version = GetVersion(_xmlDoc)

            If version = 0 Then
                _cValidacionSAT.InfoResultado = "La versión proporcionada para el comprobante no se encuentra dentro de las especificaciones del Anexo 20."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("fecha") Is Nothing Then
                _cValidacionSAT.InfoResultado = "La versión no puede ser validada debido a que no se cuenta con el atributo requerido 'fecha'."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            Else
                Try
                    fFechaFactura = _xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value
                Catch ex As Exception
                    fFechaFactura = "1900-1-1"
                End Try

                If fFechaFactura = "1900-1-1" Then
                    _cValidacionSAT.InfoResultado = "La fecha del comprobante no es válida."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    Select Case version
                        Case 2.2, 3.2
                            _cValidacionSAT.InfoResultado = "La versión del comprobante es válida."
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                        Case 2.0
                            If fFechaFactura >= CDate("2012-07-01") Then
                                _cValidacionSAT.InfoResultado = "La versión del comprobante no es válida, recuerde que para fechas posteriores al 1-Julio-2012 debe utilizar la version CFD 2.2."
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                            Else
                                _cValidacionSAT.InfoResultado = "La versión del comprobante es válida."
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                            End If
                        Case 3.0
                            If fFechaFactura >= CDate("2012-07-01") Then
                                _cValidacionSAT.InfoResultado = "La versión del comprobante no es válida, recuerde que para fechas posteriores al 1-Julio-2012 debe utilizar la version CFDI 3.2."
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                            Else
                                _cValidacionSAT.InfoResultado = "La versión del comprobante es válida."
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                            End If
                    End Select
                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.ErrorDesc = "True"
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
        End Try
    End Sub

    Public Sub GPO1_ValidaNumeroDeCertificado(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim connectObj As SqlConnection
        Dim commandObj As SqlCommand
        Dim strResultado As String = ""
        Dim strRFC As String = ""
        Dim strNoCertificado As String = ""
        Dim fFecha As Date
        Dim version As Decimal = 0.0
        Dim blnPersonaFisica As Boolean = True

        Try
            With _cValidacionSAT
                .ReglaId = "105"
                .Nombre = "Validación de número de Certificado"
                .Descripcion = "Valida que el número de certificado se encuentre dentro del listado oficial del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para expresar el número de serie del certificado de sello digital que ampara al comprobante, de acuerdo al acuse correspondiente a 20 posiciones otorgado por el sistema del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado") Is Nothing Then
                _cValidacionSAT.InfoResultado = "No existe el atributo 'noCertificado'."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado").Value.ToString.Trim = "" Then
                _cValidacionSAT.InfoResultado = "El atributo 'noCertificado' se encuentra vacío."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El número de certificado no puede ser validado debido a que no se cuenta con el atributo 'rfc' del emisor."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("fecha") Is Nothing Then
                _cValidacionSAT.InfoResultado = "El número de certificado no puede ser validado debido a que no se cuenta con el atributo 'fecha'."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            Else

                strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc").Value
                strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado").Value

                If strRFC.Length = 13 Then
                    blnPersonaFisica = True
                Else
                    blnPersonaFisica = False
                End If

                Try
                    fFecha = _xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value
                Catch ex As Exception
                    fFecha = "1900-1-1"
                End Try

                version = GetVersion(_xmlDoc)

                If version >= 2 And version < 3 Then
                    fFecha = fFecha.AddHours(+5)
                End If

                connectObj = New SqlConnection(_strConnection)
                connectObj.Open()

                commandObj = New SqlCommand("spValidaCertificado", connectObj)
                commandObj.CommandType = CommandType.StoredProcedure
                commandObj.Parameters.Add("@RFC", SqlDbType.VarChar).Value = strRFC
                commandObj.Parameters.Add("@NoCertificado", SqlDbType.VarChar).Value = strNoCertificado
                commandObj.Parameters.Add("@FechaCFD", SqlDbType.DateTime).Value = fFecha
                strResultado = commandObj.ExecuteScalar()
                connectObj.Close()


                If strResultado.Trim.Length = 0 Then
                    _cValidacionSAT.InfoResultado = String.Format("El certificado {0} es válido y se encuentra en el listado oficial del SAT.", strNoCertificado)
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                Else
                    Dim strCertificadosValidos As String = ObtieneCertificadosValidos(strRFC)

                    If blnPersonaFisica = False Then
                        ''Persona Moral
                        If strCertificadosValidos.Trim.Length > 0 Then
                            _cValidacionSAT.InfoResultado = String.Format(strResultado & " Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                            _cValidacionSAT.EstadoId = "2"
                            _cValidacionSAT.Estado = _rInvalido
                        Else
                            _cValidacionSAT.InfoResultado = String.Format(strResultado)
                            _cValidacionSAT.EstadoId = "2"
                            _cValidacionSAT.Estado = _rInvalido
                        End If
                    Else
                        ''Persona Fisica
                        If strCertificadosValidos.Trim.Length > 0 Then
                            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                            _cValidacionSAT.EstadoId = "3"
                            _cValidacionSAT.Estado = _rAlerta
                        Else
                            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). ")
                            _cValidacionSAT.EstadoId = "3"
                            _cValidacionSAT.Estado = _rAlerta
                        End If
                    End If

                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.ErrorDesc = "True"
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
        Finally
            If connectObj IsNot Nothing Then connectObj.Dispose()
        End Try
    End Sub

    Public Sub GPO1_ValidaEncriptacionSello(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal pathCertifidado As String)
        Dim strNoCertificado As String = ""
        Dim strCertificadoOriginal As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        Dim strSello As String = ""
        Dim strCadenaOriginal As String = ""
        Dim strResultado As String = ""
        Dim version As Decimal = 0.0

        Try
            With _cValidacionSAT
                .ReglaId = "106"
                .Nombre = "Validación de la encriptación del Sello"
                .Descripcion = "Valida que la encriptación del sello se haya realizado según los algoritmos especificados por el SAT en el Anexo 20."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para contener el sello digital del comprobante fiscal, al que hacen referencia las reglas de resolución miscelánea aplicable. El sello deberá ser expresado cómo una cadena de texto en formato Base 64."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            version = GetVersion(_xmlDoc)

            If _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado") Is Nothing Then
                _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'noCertificado'."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado").Value.ToString.Trim = "" Then
                _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'noCertificado' se encuentra vacío."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("sello") Is Nothing Then
                _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'sello'."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("sello").Value.ToString.Trim = "" Then
                _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'sello' se encuentra vacío."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            Else

                Try
                    strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado").Value
                Catch ex As Exception
                    strNoCertificado = ""
                End Try

                Try
                    strSello = _xmlDoc("Comprobante", _nmsp).Attributes("sello").Value
                Catch ex As Exception
                    strSello = ""
                End Try

                Try
                    'pathFtp = "ftp://ftp2.sat.gob.mx/Certificados/FEA/" & obtienePathFTPCertificadosSAT(strNoCertificado) & strNoCertificado & ".cer"
                    pathFtp = "https://rdc.sat.gob.mx/rccf/" & obtienePathFTPCertificadosSAT(strNoCertificado) & strNoCertificado & ".cer"
                    If File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                        VerirficaFileSize(pathCertifidado & "\" & strNoCertificado & ".cer")
                    End If

                    If Not File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                        Download(pathFtp, pathCertifidado & "\" & strNoCertificado & ".cer")
                    End If

                    If File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                        strCertificadoOriginal = objCert.GeneraCertificado(pathCertifidado & "\" & strNoCertificado & ".cer")
                        strCertificadoOriginal = formatearCertificado(strCertificadoOriginal)
                        If strCertificadoOriginal Is Nothing OrElse strCertificadoOriginal = "" Then
                            strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("certificado").Value
                        End If
                    End If
                Catch ex As Exception
                    Try
                        If _xmlDoc("Comprobante", _nmsp).Attributes("certificado") IsNot Nothing Then
                            strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("certificado").Value
                        End If
                    Catch exx As Exception
                        strCertificadoOriginal = ""
                    End Try
                   
                End Try

                If strCertificadoOriginal.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el certificado de sello digital."
                    _cValidacionSAT.EstadoId = "3"
                    _cValidacionSAT.Estado = _rAlerta
                Else
                    strCadenaOriginal = GeneraCadenaOriginal(_xmlDoc.InnerXml, version)
                    strResultado = ValidaSelloDigital(strSello, strCertificadoOriginal, strCadenaOriginal, strNoCertificado)


                    If strResultado = "Sello con digestión SHA1" Then
                        If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value) >= CDate("2011-01-01") Then
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.InfoResultado = "La encriptación del sello es válida."
                        Else
                            _cValidacionSAT.EstadoId = "2"
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.InfoResultado = "La encriptación del sello no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Enero-2011 para la digestion SHA1."
                        End If
                    ElseIf strResultado = "Sello con digestión MD5" Then
                        If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value) < CDate("2011-01-01") Then
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.InfoResultado = "La encriptación del sello es válida."
                        Else
                            _cValidacionSAT.EstadoId = "2"
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.InfoResultado = "La encriptación del sello no es válida debido a que la fecha del comprobante debe ser menor a 1-Enero-2011 para la digestion MD5."
                        End If
                    ElseIf strResultado = "La digestión del sello no es la requerida por el SAT, verifique que el contenido de su comprobante no haya sido modificado. ( verificar caracteres especiales y acentos )" Then
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.InfoResultado = strResultado
                    Else
                        _cValidacionSAT.EstadoId = "1"
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.InfoResultado = "La encriptación del sello es válida."
                    End If
                End If
            End If

        Catch ex As Exception
            Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")
            _cValidacionSAT.ErrorDesc = "False"
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = "El Sello es inválido, por favor verifique que el sellado se realizó con el algoritmo requerido por el SAT."
            _cValidacionSAT.InfoTecnica = "Sello inválido: " & ex.Message
            '_cValidacionSAT.InfoTecnica = ex.ToString
        End Try
    End Sub

    Public Sub GPO1_ValidaContenidoCertificado(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal pathCertifidado As String, ByRef _flgExisteCertificado As Boolean)
        Dim strNoCertificado As String = ""
        Dim strCertificadoOriginal As String = ""
        Dim strCertificadoSAT As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        Dim strResultado As String = ""
        Dim version As Decimal = 0.0

        Try
            With _cValidacionSAT
                .ReglaId = "107"
                .Nombre = "Validación del Contenido del Certificado"
                .Descripcion = "Valida que el contenido proporcionado en el atributo Certificado corresponda al contenido del Certificado que se encuentra en el SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo opcional que sirve para expresar el certificado de sello digital que ampara al comprobante como texto, en formato base 64."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            version = GetVersion(_xmlDoc)

            If _xmlDoc("Comprobante", _nmsp).Attributes("certificado") IsNot Nothing Then
                _flgExisteCertificado = True
                If _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "La validación del certificado no se puede realizar debido a que no se cuenta con el atributo 'noCertificado'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado").Value.ToString.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "La validación del certificado no se puede realizar debido a que el atributo 'noCertificado' se encuentra vacío."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else

                    Try
                        strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado").Value
                    Catch ex As Exception
                        strNoCertificado = ""
                    End Try

                    strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("certificado").Value

                    'pathFtp = "ftp://ftp2.sat.gob.mx/Certificados/FEA/" & obtienePathFTPCertificadosSAT(strNoCertificado) & strNoCertificado & ".cer"
                    pathFtp = "https://rdc.sat.gob.mx/rccf/" & obtienePathFTPCertificadosSAT(strNoCertificado) & strNoCertificado & ".cer"
                    If File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                        VerirficaFileSize(pathCertifidado & "\" & strNoCertificado & ".cer")
                    End If

                    Try
                        If Not File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                            Download(pathFtp, pathCertifidado & "\" & strNoCertificado & ".cer")
                        End If

                        If File.Exists(pathCertifidado & "\" & strNoCertificado & ".cer") Then
                            strCertificadoSAT = objCert.GeneraCertificado(pathCertifidado & "\" & strNoCertificado & ".cer")
                            strCertificadoSAT = formatearCertificado(strCertificadoSAT)
                        End If

                        If strCertificadoSAT Is Nothing Then
                            _cValidacionSAT.EstadoId = "3"
                            _cValidacionSAT.Estado = _rAlerta
                            _cValidacionSAT.InfoResultado = "El contenido del certificado no pudo ser verificado debido a que no se encuentra en el repositorio de certificados del SAT."
                        ElseIf strCertificadoOriginal = strCertificadoSAT Then
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.InfoResultado = "El contenido del certificado es válido."
                        Else
                            _cValidacionSAT.EstadoId = "3"
                            _cValidacionSAT.Estado = _rAlerta
                            _cValidacionSAT.InfoResultado = "El contenido del certificado es inválido debido a que es diferente al contenido del certificado que se encuentra en el Sitio del SAT, esto puede ser causa de invalidez en el sello."
                        End If
                    Catch ex As Exception
                        _cValidacionSAT.EstadoId = "3"
                        _cValidacionSAT.Estado = _rAlerta
                        _cValidacionSAT.InfoResultado = "La validación del certificado no se puede realizar debido a que no se encuentra disponible el certificado en el servidor del SAT."
                    End Try

                End If
            Else
                _flgExisteCertificado = False
            End If


        Catch ex As Exception
            Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")
            _cValidacionSAT.ErrorDesc = "False"
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            '_cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.Estado = "Sello inválido: " & ex.Message
            '_cValidacionSAT.InfoTecnica = ex.ToString
        End Try
    End Sub

End Class
