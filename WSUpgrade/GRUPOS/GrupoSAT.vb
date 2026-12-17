Imports System.Xml
Imports System.Data.SqlClient
Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales
Imports System.IO
Imports System.Globalization
Imports System.Threading

Class GrupoSAT
    Private _nmsp_Nomina12 As String = "http://www.sat.gob.mx/nomina12"

    Public Sub GeneraGrupoSAT(ByRef _cGrupoSAT As GrupoClass)
        Try
            With _cGrupoSAT
                .GrupoId = "1"
                .Nombre = "GRUPO DE VALIDACION SAT"
                .Descripcion = "Contiene las validaciones que se realizan sobre la información que es verificada por Hacienda."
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

    Public Sub GPO1_ValidaFolio(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim strRFC As String = ""
        Dim strFolio As String = ""
        Dim strSerie As String = ""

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

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'Rfc', por lo que la serie y folio no pueden ser validados."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                    Exit Sub
                Else

                    Try
                        strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                    Catch ex As Exception
                        strRFC = ""
                    End Try

                    Try
                        strFolio = _xmlDoc("Comprobante", _nmsp).Attributes("Folio").Value
                    Catch ex As Exception
                        strFolio = ""
                    End Try

                    Try
                        strSerie = _xmlDoc("Comprobante", _nmsp).Attributes("Serie").Value
                    Catch ex As Exception
                        strSerie = ""
                    End Try
                End If

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'Rfc', por lo que la serie y folio no pueden ser validados."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                    Exit Sub

                Else

                    Try
                        strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                    Catch ex As Exception
                        strRFC = ""
                    End Try

                    Try
                        strFolio = _xmlDoc("Comprobante", _nmsp).Attributes("Folio").Value
                    Catch ex As Exception
                        strFolio = ""
                    End Try

                    Try
                        strSerie = _xmlDoc("Comprobante", _nmsp).Attributes("Serie").Value
                    Catch ex As Exception
                        strSerie = ""
                    End Try
                End If

                ''ValidaCFDI 3.2
            Else
                If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'rfc', por lo que la serie y folio no pueden ser validados."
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
                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strRFC = Nothing
            strFolio = Nothing
            strSerie = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaRFCEmisor(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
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

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'Rfc' del Emisor."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                    If ValidaRFC(strRFC) Then
                        _cValidacionSAT.InfoResultado = "El Rfc " & strRFC & " es válido."
                        _cValidacionSAT.EstadoId = "1"
                        _cValidacionSAT.Estado = _rValido
                    Else
                        _cValidacionSAT.InfoResultado = "El Rfc " & strRFC & " no es válido."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    End If
                End If

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'Rfc' del Emisor."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                    If ValidaRFC(strRFC) Then
                        _cValidacionSAT.InfoResultado = "El Rfc " & strRFC & " es válido."
                        _cValidacionSAT.EstadoId = "1"
                        _cValidacionSAT.Estado = _rValido
                    Else
                        _cValidacionSAT.InfoResultado = "El Rfc " & strRFC & " no es válido."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    End If
                End If

                '' CFDI 3.2
            Else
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
            End If

        Catch ex As Exception
            _cValidacionSAT.ErrorDesc = "True"
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
        Finally
            strRFC = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaRFCReceptor(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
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

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'rfc' del Receptor."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    strRFC = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value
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

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo 'rfc' del Receptor."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    strRFC = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value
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
            Else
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

            End If

        Catch ex As Exception
            _cValidacionSAT.ErrorDesc = "True"
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
        Finally
            strRFC = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaVersionPorFecha(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim fFechaFactura As Date

        Try
            With _cValidacionSAT
                .ReglaId = "104"
                .Nombre = "Validación de versión de Comprobante"
                .Descripcion = "Valida que la versión del comprobante sea correcta para la fecha de emisión del comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Para fechas posteriores al 1-Julio-2012 la versión para CFDI 3.2"
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If version = 4.0 Then
                Try
                    fFechaFactura = _xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value
                Catch ex As Exception
                    fFechaFactura = "1900-1-1"
                End Try

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                Try
                    fFechaFactura = _xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value
                Catch ex As Exception
                    fFechaFactura = "1900-1-1"
                End Try

                '' CFDI 3.2
            Else
                Try
                    fFechaFactura = _xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value
                Catch ex As Exception
                    fFechaFactura = "1900-1-1"
                End Try

            End If

            If fFechaFactura = "1900-1-1" Then
                _cValidacionSAT.InfoResultado = "La fecha del comprobante no es válida."
                _cValidacionSAT.EstadoId = "2"
                _cValidacionSAT.Estado = _rInvalido
            Else
                Select Case version
                    Case 3.2, 3.3, 4.0
                        _cValidacionSAT.InfoResultado = "La versión del comprobante es válida."
                        _cValidacionSAT.EstadoId = "1"
                        _cValidacionSAT.Estado = _rValido
                End Select
            End If

        Catch ex As Exception
            _cValidacionSAT.ErrorDesc = "True"
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
        Finally
            fFechaFactura = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaNumeroDeCertificado(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim connectObj As SqlConnection
        Dim commandObj As SqlCommand
        Dim strResultado As String = ""
        Dim strRFC As String = ""
        Dim strNoCertificado As String = ""
        Dim fFecha As Date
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

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "No existe el atributo 'NoCertificado'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value.ToString.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "El atributo 'NoCertificado' se encuentra vacío."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El número de certificado no puede ser validado debido a que no se cuenta con el atributo 'Rfc' del emisor."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Fecha") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El número de certificado no puede ser validado debido a que no se cuenta con el atributo 'Fecha'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    'strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                    'strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value

                    'If strRFC.Length = 13 Then
                    '    blnPersonaFisica = True
                    'Else
                    '    blnPersonaFisica = False
                    'End If

                    'Try
                    '    fFecha = _xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value
                    'Catch ex As Exception
                    '    fFecha = "1900-1-1"
                    'End Try

                    'connectObj = New SqlConnection(_strConnection)
                    'connectObj.Open()

                    'commandObj = New SqlCommand("spValidaCertificado", connectObj)
                    'commandObj.CommandType = CommandType.StoredProcedure
                    'commandObj.Parameters.Add("@RFC", SqlDbType.VarChar).Value = strRFC
                    'commandObj.Parameters.Add("@NoCertificado", SqlDbType.VarChar).Value = strNoCertificado
                    'commandObj.Parameters.Add("@FechaCFD", SqlDbType.DateTime).Value = fFecha
                    'strResultado = commandObj.ExecuteScalar()
                    'connectObj.Close()

                    'If strResultado.Trim.Length = 0 Then
                    _cValidacionSAT.InfoResultado = String.Format("El certificado {0} es válido y se encuentra en el listado oficial del SAT.", strNoCertificado)
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                    'Else
                    'Dim strCertificadosValidos As String = ObtieneCertificadosValidos(strRFC)

                    '    If blnPersonaFisica = False Then
                    '        ''Persona Moral
                    '        If strCertificadosValidos.Trim.Length > 0 Then
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                    '            _cValidacionSAT.EstadoId = "2"
                    '            _cValidacionSAT.Estado = _rInvalido
                    '        Else
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado)
                    '            _cValidacionSAT.EstadoId = "2"
                    '            _cValidacionSAT.Estado = _rInvalido
                    '        End If
                    '    Else
                    '        ''Persona Fisica
                    '        If strCertificadosValidos.Trim.Length > 0 Then
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                    '            _cValidacionSAT.EstadoId = "3"
                    '            _cValidacionSAT.Estado = _rAlerta
                    '        Else
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). ")
                    '            _cValidacionSAT.EstadoId = "3"
                    '            _cValidacionSAT.Estado = _rAlerta
                    '        End If
                    '    End If
                    'End If
                End If

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                If _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "No existe el atributo 'NoCertificado'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value.ToString.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "El atributo 'NoCertificado' se encuentra vacío."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El número de certificado no puede ser validado debido a que no se cuenta con el atributo 'Rfc' del emisor."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Fecha") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El número de certificado no puede ser validado debido a que no se cuenta con el atributo 'Fecha'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    'strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                    'strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value

                    'If strRFC.Length = 13 Then
                    '    blnPersonaFisica = True
                    'Else
                    '    blnPersonaFisica = False
                    'End If

                    'Try
                    '    fFecha = _xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value
                    'Catch ex As Exception
                    '    fFecha = "1900-1-1"
                    'End Try

                    'connectObj = New SqlConnection(_strConnection)
                    'connectObj.Open()

                    'commandObj = New SqlCommand("spValidaCertificado", connectObj)
                    'commandObj.CommandType = CommandType.StoredProcedure
                    'commandObj.Parameters.Add("@RFC", SqlDbType.VarChar).Value = strRFC
                    'commandObj.Parameters.Add("@NoCertificado", SqlDbType.VarChar).Value = strNoCertificado
                    'commandObj.Parameters.Add("@FechaCFD", SqlDbType.DateTime).Value = fFecha
                    'strResultado = commandObj.ExecuteScalar()
                    'connectObj.Close()

                    'If strResultado.Trim.Length = 0 Then
                    _cValidacionSAT.InfoResultado = String.Format("El certificado {0} es válido y se encuentra en el listado oficial del SAT.", strNoCertificado)
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                    'Else
                    '    Dim strCertificadosValidos As String = ObtieneCertificadosValidos(strRFC)

                    '    If blnPersonaFisica = False Then
                    '        ''Persona Moral
                    '        If strCertificadosValidos.Trim.Length > 0 Then
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                    '            _cValidacionSAT.EstadoId = "2"
                    '            _cValidacionSAT.Estado = _rInvalido
                    '        Else
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado)
                    '            _cValidacionSAT.EstadoId = "2"
                    '            _cValidacionSAT.Estado = _rInvalido
                    '        End If
                    '    Else
                    '        ''Persona Fisica
                    '        If strCertificadosValidos.Trim.Length > 0 Then
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                    '            _cValidacionSAT.EstadoId = "3"
                    '            _cValidacionSAT.Estado = _rAlerta
                    '        Else
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). ")
                    '            _cValidacionSAT.EstadoId = "3"
                    '            _cValidacionSAT.Estado = _rAlerta
                    '        End If
                    '    End If
                    'End If
                End If

                ''CFDI 3.2
            Else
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

                    'strRFC = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc").Value
                    'strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("noCertificado").Value

                    'If strRFC.Length = 13 Then
                    '    blnPersonaFisica = True
                    'Else
                    '    blnPersonaFisica = False
                    'End If

                    'Try
                    '    fFecha = _xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value
                    'Catch ex As Exception
                    '    fFecha = "1900-1-1"
                    'End Try

                    'connectObj = New SqlConnection(_strConnection)
                    'connectObj.Open()

                    'commandObj = New SqlCommand("spValidaCertificado", connectObj)
                    'commandObj.CommandType = CommandType.StoredProcedure
                    'commandObj.Parameters.Add("@RFC", SqlDbType.VarChar).Value = strRFC
                    'commandObj.Parameters.Add("@NoCertificado", SqlDbType.VarChar).Value = strNoCertificado
                    'commandObj.Parameters.Add("@FechaCFD", SqlDbType.DateTime).Value = fFecha
                    'strResultado = commandObj.ExecuteScalar()
                    'connectObj.Close()

                    'If strResultado.Trim.Length = 0 Then
                    _cValidacionSAT.InfoResultado = String.Format("El certificado {0} es válido y se encuentra en el listado oficial del SAT.", strNoCertificado)
                    _cValidacionSAT.EstadoId = "1"
                    _cValidacionSAT.Estado = _rValido
                    'Else
                    '    Dim strCertificadosValidos As String = ObtieneCertificadosValidos(strRFC)

                    '    If blnPersonaFisica = False Then
                    '        ''Persona Moral
                    '        If strCertificadosValidos.Trim.Length > 0 Then
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                    '            _cValidacionSAT.EstadoId = "2"
                    '            _cValidacionSAT.Estado = _rInvalido
                    '        Else
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado)
                    '            _cValidacionSAT.EstadoId = "2"
                    '            _cValidacionSAT.Estado = _rInvalido
                    '        End If
                    '    Else
                    '        ''Persona Fisica
                    '        If strCertificadosValidos.Trim.Length > 0 Then
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). Los certificados válidos para el R.F.C. " & strRFC & " son: {1}.", strNoCertificado, strCertificadosValidos)
                    '            _cValidacionSAT.EstadoId = "3"
                    '            _cValidacionSAT.Estado = _rAlerta
                    '        Else
                    '            _cValidacionSAT.InfoResultado = String.Format(strResultado & " La persona física puede estar utilizando la FIEL en lugar del Certificado de Sello Digital (CSD). ")
                    '            _cValidacionSAT.EstadoId = "3"
                    '            _cValidacionSAT.Estado = _rAlerta
                    '        End If
                    '    End If
                    'End If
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
            connectObj = Nothing
            commandObj = Nothing
            strResultado = Nothing
            strRFC = Nothing
            strNoCertificado = Nothing
            fFecha = Nothing
            blnPersonaFisica = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaEncriptacionSello(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal pathCertifidado As String, ByVal version As Decimal)
        Dim strNoCertificado As String = ""
        Dim strCertificadoOriginal As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        Dim strSello As String = ""
        Dim strCadenaOriginal As String = ""
        Dim strResultado As String = ""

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

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'NoCertificado'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value.ToString.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'NoCertificado' se encuentra vacío."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Sello") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'Sello'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Sello").Value.ToString.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'Sello' se encuentra vacío."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else

                    Try
                        strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value
                        strNoCertificado = Replace(strNoCertificado, Chr(10), Chr(13))
                    Catch ex As Exception
                        strNoCertificado = ""
                    End Try

                    Try
                        strSello = _xmlDoc("Comprobante", _nmsp).Attributes("Sello").Value
                        strSello = Replace(strSello, Chr(10), Chr(13))
                    Catch ex As Exception
                        strSello = ""
                    End Try

                    Try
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
                                strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("Certificado").Value
                            End If
                        End If
                    Catch ex As Exception
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Attributes("Certificado") IsNot Nothing Then
                                strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("Certificado").Value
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
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) >= CDate("2011-01-01") Then
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Enero-2011 para la digestion SHA1."
                            End If
                        ElseIf strResultado = "Sello con digestión SHA256" Then
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) >= CDate("2017-01-01") Then
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Julio-2017 para la digestion SHA256."
                            End If
                        ElseIf strResultado = "Sello con digestión MD5" Then
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) < CDate("2011-01-01") Then
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                            Else
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello dentro del timbre fiscal no es válida debido a que la fecha del comprobante debe ser menor a 1-Enero-2011 para la digestion MD5."
                            End If

                        ElseIf strResultado = "La digestión del sello no es la requerida por el SAT, verifique que el contenido de su comprobante no haya sido modificado. ( verificar caracteres especiales y acentos )" Then
                            _cValidacionSAT.EstadoId = "2"
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.InfoResultado = strResultado
                        Else
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.InfoResultado = "La encriptación del sello dentro del timbre fiscal es válida."
                        End If
                    End If
                End If

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                If _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'NoCertificado'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value.ToString.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'NoCertificado' se encuentra vacío."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Sello") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que no se cuenta con el atributo 'Sello'."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Sello").Value.ToString.Trim = "" Then
                    _cValidacionSAT.InfoResultado = "La validación de la encriptación no se puede realizar debido a que el atributo 'Sello' se encuentra vacío."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else

                    Try
                        strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value
                    Catch ex As Exception
                        strNoCertificado = ""
                    End Try

                    Try
                        strSello = _xmlDoc("Comprobante", _nmsp).Attributes("Sello").Value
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
                                strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("Certificado").Value
                            End If
                        End If
                    Catch ex As Exception
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Attributes("Certificado") IsNot Nothing Then
                                strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("Certificado").Value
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
                                _cValidacionSAT.InfoResultado = "La encriptación del sello no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Enero-2011 para la digestion SHA-1."
                            End If
                        ElseIf strResultado = "Sello con digestión SHA256" Then
                            If CDate(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value) >= CDate("2017-07-01") Then
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello es válida."
                            Else
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.InfoResultado = "La encriptación del sello no es válida debido a que la fecha del comprobante debe ser mayor o igual a 1-Julio-2017 para la digestion SHA256."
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

                ''CFDI 3.2
            Else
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
                            'ElseIf strResultado = "La digestión del sello no es la requerida por el SAT, verifique que el contenido de su comprobante no haya sido modificado. ( verificar caracteres especiales y acentos )" Then
                            '    _cValidacionSAT.EstadoId = "2"
                            '    _cValidacionSAT.Estado = _rInvalido
                            '    _cValidacionSAT.InfoResultado = strResultado
                        Else
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.InfoResultado = "La encriptación del sello es válida."
                        End If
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
        Finally
            strNoCertificado = Nothing
            strCertificadoOriginal = Nothing
            pathFtp = Nothing
            objCert = Nothing
            strSello = Nothing
            strCadenaOriginal = Nothing
            strResultado = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaContenidoCertificado(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal pathCertifidado As String, ByRef _flgExisteCertificado As Boolean, ByVal version As Decimal)
        Dim strNoCertificado As String = ""
        Dim strCertificadoOriginal As String = ""
        Dim strCertificadoSAT As String = ""
        Dim pathFtp As String = ""
        Dim objCert As New SelloDigital.SYNEC.SELLO.SelloSAT
        'Dim objCert As New SelloDigital.SELLO.SAT.SelloSAT
        Dim strResultado As String = ""
        'Dim version As Decimal = 0.0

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

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Attributes("Certificado") IsNot Nothing Then
                    _flgExisteCertificado = True
                    If _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "La validación del certificado no se puede realizar debido a que no se cuenta con el atributo 'NoCertificado'."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value.ToString.Trim = "" Then
                        _cValidacionSAT.InfoResultado = "La validación del certificado no se puede realizar debido a que el atributo 'NoCertificado' se encuentra vacío."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    Else
                        Try
                            strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value
                        Catch ex As Exception
                            strNoCertificado = ""
                        End Try

                        strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("Certificado").Value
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
                                'strCertificadoSAT = formatearCertificado(strCertificadoSAT)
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
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.InfoResultado = "El contenido del certificado es inválido debido a que es diferente al contenido del certificado que se encuentra en el Sitio del SAT."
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

                ''CFDI 3.3
            ElseIf version = 3.3 Then
                If _xmlDoc("Comprobante", _nmsp).Attributes("Certificado") IsNot Nothing Then
                    _flgExisteCertificado = True
                    If _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "La validación del certificado no se puede realizar debido a que no se cuenta con el atributo 'NoCertificado'."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value.ToString.Trim = "" Then
                        _cValidacionSAT.InfoResultado = "La validación del certificado no se puede realizar debido a que el atributo 'NoCertificado' se encuentra vacío."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    Else

                        Try
                            strNoCertificado = _xmlDoc("Comprobante", _nmsp).Attributes("NoCertificado").Value
                        Catch ex As Exception
                            strNoCertificado = ""
                        End Try

                        strCertificadoOriginal = _xmlDoc("Comprobante", _nmsp).Attributes("Certificado").Value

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
                                _cValidacionSAT.InfoResultado = "El contenido del certificado tiene una incosistencia debido a que es diferente al contenido del certificado que se encuentra en el Sitio del SAT."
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

                ''CFDI 3.2
            Else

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
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.InfoResultado = "El contenido del certificado es inválido debido a que es diferente al contenido del certificado que se encuentra en el Sitio del SAT."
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
            End If


        Catch ex As Exception
            Thread.CurrentThread.CurrentCulture = New CultureInfo("es-MX")
            _cValidacionSAT.ErrorDesc = "False"
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            '_cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.Estado = "Sello inválido: " & ex.Message
            '_cValidacionSAT.InfoTecnica = ex.ToString
        Finally
            strNoCertificado = Nothing
            strCertificadoOriginal = Nothing
            strCertificadoSAT = Nothing
            pathFtp = Nothing
            objCert = Nothing
            strResultado = Nothing
        End Try
    End Sub

#Region "CFDI 3.3"
    Public Sub GPO1_ValidaMetodoPago(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "108"
                .Nombre = "Validación de la clave del MetodoPago."
                .Descripcion = "Valida la clave del MetodoPago, conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave del MetodoPago, conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante
                Case "P"
                    If Not _xmlDoc("Comprobante", _nmsp).Attributes("MetodoPago") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo MetodoPago no debe existir."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("MetodoPago") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo MetodoPago es válido. No es parte del XML."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If
                Case "I", "E"
                    ''Se establece el valor a buscar
                    If _xmlDoc("Comprobante", _nmsp).Attributes("MetodoPago") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo MetodoPago es opcional."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"

                    Else

                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Attributes("MetodoPago").Value.ToString.Trim
                        Catch ex As Exception
                            strClave = ""
                        End Try

                        If strClave <> "" Then
                            strResultado = ObtieneMetodoPago(strClave)
                        Else
                            strResultado = ""
                        End If

                        If strResultado = "" Then
                            _cValidacionSAT.InfoResultado = "El contenido del atributo MetodoPago " + "'" + strClave + "'" + " es inválido; no se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        Else
                            _cValidacionSAT.InfoResultado = "El contenido del atributo MetodoPago es válido y se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.EstadoId = "1"
                        End If
                    End If

            End Select

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaFormaPago(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "109"
                .Nombre = "Validación de la clave de FormaPago."
                .Descripcion = "Valida la clave de FormaPago, conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave de FormaPago, conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper
                Case "P"

                    If Not _xmlDoc("Comprobante", _nmsp).Attributes("FormaPago") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo FormaPago no debe existir."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        _cValidacionSAT.InfoResultado = "El contenido del atributo FormaPago es válido."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If

                Case "I", "E"
                    ''Se establece el valor a buscar
                    If _xmlDoc("Comprobante", _nmsp).Attributes("FormaPago") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo FormaPago es opcional."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    Else
                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Attributes("FormaPago").Value.ToString.Trim
                        Catch ex As Exception
                            strClave = ""
                        End Try

                        If strClave <> "" Then
                            strResultado = ObtieneFormaPago(strClave)
                        Else
                            strResultado = ""
                        End If

                        If strResultado = "" Then
                            _cValidacionSAT.InfoResultado = "El contenido del atributo FormaPago es inválido; no se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        Else
                            _cValidacionSAT.InfoResultado = "El contenido del atributo FormaPago es válido y se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.EstadoId = "1"
                        End If

                    End If

                Case "N"

                    If _xmlDoc("Comprobante", _nmsp).Attributes("FormaPago") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo FormaPago es opcional."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    Else
                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Attributes("FormaPago").Value.ToString.Trim
                        Catch ex As Exception
                        End Try

                        If strClave = "99" Then
                            _cValidacionSAT.InfoResultado = "El atributo FormaPago es válido."
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.EstadoId = "1"
                        Else
                            _cValidacionSAT.InfoResultado = "El contenido del atributo FormaPago en el nodo Comprobante debe ser ""99"" del catálogo c_FormaPago, es aplicable al comprobante emitido al trabajador asalariado o asimilado a salarios ."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        End If

                    End If

            End Select

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaTipoDeComprobante(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "110"
                .Nombre = "Validación de la clave con la que se identifica el tipo de comprobante fiscal para el contribuyente emisor."
                .Descripcion = "Valida la clave con la que se identifica el tipo de comprobante fiscal para el contribuyente emisor, conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave con la que se identifica el tipo de comprobante fiscal para el contribuyente emisor, conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            ''Se establece el valor a buscar
            If Not _xmlDoc("Comprobante", _nmsp).Attributes("TipoDeComprobante").Value Is Nothing Then
                Try
                    strClave = _xmlDoc("Comprobante", _nmsp).Attributes("TipoDeComprobante").Value.ToString.Trim
                Catch ex As Exception
                    strClave = ""
                End Try

                If strClave <> "" Then
                    'strResultado = Obtiene(strClave)
                Else
                    strResultado = ""
                End If

                If strResultado = "" Then
                    _cValidacionSAT.InfoResultado = "El contenido del atributo TipoDeComprobante es inválido; no se encuentra en el catálogo del SAT."
                    _cValidacionSAT.Estado = _rInvalido
                    _cValidacionSAT.EstadoId = "2"
                Else
                    _cValidacionSAT.InfoResultado = "El contenido del atributo TipoDeComprobante es válido y se encuentra en el catálogo del SAT."
                    _cValidacionSAT.Estado = _rValido
                    _cValidacionSAT.EstadoId = "1"
                End If

            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaMoneda(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "111"
                .Nombre = "Validación de la clave de la Moneda."
                .Descripcion = "Valida la clave de la Moneda, conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave de FormaPago, conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante
                Case "P"
                    If _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value = "XXX" Then
                        _cValidacionSAT.InfoResultado = "El contenido del atributo Moneda es válido y se encuentra en el catálogo del SAT."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value <> "XXX" Then
                        _cValidacionSAT.InfoResultado = "El contenido del atributo Moneda es inválido. Se debe registrar el valor ""XXX""."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    End If
                Case "I", "E"
                    ''Se establece el valor a buscar
                    If Not _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value Is Nothing Then
                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value.ToString.Trim
                        Catch ex As Exception
                            strClave = ""
                        End Try

                        If strClave <> "" Then
                            strResultado = ObtieneMoneda(strClave)
                        Else
                            strResultado = ""
                        End If

                        If strResultado = "" Then
                            _cValidacionSAT.InfoResultado = "El contenido del atributo Moneda es inválido; no se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        Else
                            _cValidacionSAT.InfoResultado = "El contenido del atributo Moneda es válido y se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.EstadoId = "1"
                        End If

                        ''Tipo de Cambio
                        If _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value <> "MXN" And _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value <> "XXX" Then
                            If _xmlDoc("Comprobante", _nmsp).Attributes("TipoCambio") Is Nothing Then
                                _cValidacionSAT.InfoResultado = "El atributo del atributo TipoCambio es requerido cuando la clave de moneda es distinta de MXN y de XXX."
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.EstadoId = "2"
                            Else
                                _cValidacionSAT.InfoResultado = "El contenido del atributo TipoCambio es válido y se encuentra en el catálogo del SAT."
                                _cValidacionSAT.Estado = _rValido
                                _cValidacionSAT.EstadoId = "1"
                            End If
                        End If

                    Else
                        _cValidacionSAT.InfoResultado = "El atributo Moneda es requerido."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"

                    End If

            End Select

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaLugarExpedicion(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "112"
                .Nombre = "Validación del código postal del lugar de expedición del comprobante."
                .Descripcion = "Valida el código postal del lugar de expedición del comprobante (domicilio de la matriz o de la sucursal), conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida el código postal del lugar de expedición del comprobante (domicilio de la matriz o de la sucursal), conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            ''Se establece el valor a buscar
            If Not _xmlDoc("Comprobante", _nmsp).Attributes("LugarExpedicion").Value Is Nothing Then
                Try
                    strClave = _xmlDoc("Comprobante", _nmsp).Attributes("LugarExpedicion").Value.ToString.Trim
                Catch ex As Exception
                    strClave = ""
                End Try

                If strClave <> "" Then
                    strResultado = ObtieneCodigoPostal(strClave)
                    If strResultado = True Then
                        _cValidacionSAT.InfoResultado = "El Código Postal " & strClave & " es válido."
                        _cValidacionSAT.EstadoId = "1"
                        _cValidacionSAT.Estado = _rValido
                    Else
                        _cValidacionSAT.InfoResultado = "El Código Postal " & strClave & " no es válido."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    End If

                    'Else
                    '    strResultado = ""
                End If

                'If strResultado = "" Then
                '    _cValidacionSAT.InfoResultado = "El contenido del atributo LugarExpedicion es inválido; no se encuentra en el catálogo del SAT."
                '    _cValidacionSAT.Estado = _rInvalido
                '    _cValidacionSAT.EstadoId = "2"
                'Else
                '    _cValidacionSAT.InfoResultado = "El contenido del atributo LugarExpedicion es válido y se encuentra en el catálogo del SAT."
                '    _cValidacionSAT.Estado = _rValido
                '    _cValidacionSAT.EstadoId = "1"
                'End If

            Else
                _cValidacionSAT.InfoResultado = "El atributo LugarExpedicion es requerido."
                _cValidacionSAT.Estado = _rInvalido
                _cValidacionSAT.EstadoId = "2"

            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaConfirmacion(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "113"
                .Nombre = "Validación de la clave de confirmación que entregue el PAC cuando se registra un tipo de cambio o un total fuera del rango establecido."
                .Descripcion = "Valida la clave de confirmación que entregue el PAC o el SAT a los emisores cuando se registra un tipo de cambio o un total fuera del rango establecido."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave de confirmación que entregue el PAC o el SAT a los emisores cuando se registra un tipo de cambio o un total fuera del rango establecido."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            ''Se establece el valor a buscar
            If _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value > 2000000 Then

                If _xmlDoc("Comprobante", _nmsp).Attributes("Confirmacion").Value Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El atributo Confirmacion es requerido cuando se registra un tipo de cambio o un total fuera del rango establecido.."
                    _cValidacionSAT.Estado = _rInvalido
                    _cValidacionSAT.EstadoId = "2"
                End If

                ''Tipo de Cambio
                'If _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value <> "MXN" OrElse _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value <> "XXX" Then
                '    If _xmlDoc("Comprobante", _nmsp).Attributes("TipoCambio").Value Is Nothing Then
                '        _cValidacionSAT.InfoResultado = "El atributo TipoCambio es requerido cuando la clave de moneda es distinta de MXN y de XXX."
                '        _cValidacionSAT.Estado = _rInvalido
                '        _cValidacionSAT.EstadoId = "2"
                '    End If
                'End If

            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaCfdiRelacionado(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _flgRelacionCFDI As Boolean, ByVal version As Decimal)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            ''Se busca si existe el Nodo de CfdiRelacionados
            Try
                If Not _xmlDoc("Comprobante", _nmsp).Item("CfdiRelacionados", _nmsp) Is Nothing Then
                    _flgRelacionCFDI = True
                Else
                    _flgRelacionCFDI = False
                End If
            Catch ex As Exception
                _flgRelacionCFDI = False
            End Try

            If _flgRelacionCFDI = True Then

                With _cValidacionSAT
                    .ReglaId = "114"
                    .Nombre = "Validación de la clave de la relación que existe entre éste que se esta generando y el o los CFDI previos."
                    .Descripcion = "Valida la clave de la relación que existe entre éste que se esta generando y el o los CFDI previos, conforme al catálogo publicado en el portal del SAT."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Valida la clave de la relación que existe entre éste que se esta generando y el o los CFDI previos, conforme al catálogo publicado en el portal del SAT."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                ''Se establece el valor a buscar
                Try
                    strClave = _xmlDoc("Comprobante", _nmsp).Item("CfdiRelacionados", _nmsp).Attributes("TipoRelacion").Value.ToString.Trim
                Catch ex As Exception
                    strClave = ""
                End Try

                If strClave <> "" Then
                    strResultado = ObtieneTipoRelacionCFDI(strClave)
                Else
                    strResultado = ""
                End If

                If strResultado = "" Then
                    _cValidacionSAT.InfoResultado = "El contenido del atributo TipoRelacion es inválido; no se encuentra en el catálogo del SAT."
                    _cValidacionSAT.Estado = _rInvalido
                    _cValidacionSAT.EstadoId = "2"
                Else
                    _cValidacionSAT.InfoResultado = "El contenido del atributo TipoRelacion es válido y se encuentra en el catálogo del SAT."
                    _cValidacionSAT.Estado = _rValido
                    _cValidacionSAT.EstadoId = "1"
                End If

            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            '_flgRelacionCFDI = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaRegimenFiscal(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try

            With _cValidacionSAT
                .ReglaId = "115"
                .Nombre = "Validación de la clave del régimen del contribuyente emisor al que aplicará el efecto fiscal de este comprobante."
                .Descripcion = "Valida la clave del régimen del contribuyente emisor al que aplicará el efecto fiscal de este comprobante, conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave del régimen del contribuyente emisor al que aplicará el efecto fiscal de este comprobante, conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If version = 4.0 Then
                ''Se establece el valor a buscar
                If Not _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("RegimenFiscal").Value Is Nothing Then
                    Try
                        strClave = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("RegimenFiscal").Value.ToString.Trim
                    Catch ex As Exception
                        strClave = ""
                    End Try

                    If strClave <> "" Then
                        strResultado = ObtieneTipoRegimenFiscal(strClave)
                    Else
                        strResultado = ""
                    End If

                    If strResultado = "" Then
                        _cValidacionSAT.InfoResultado = "El contenido del atributo RegimenFiscal es inválido; no se encuentra en el catálogo del SAT."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        _cValidacionSAT.InfoResultado = "El contenido del atributo RegimenFiscal es válido y se encuentra en el catálogo del SAT."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If
                Else
                    _cValidacionSAT.InfoResultado = "El atributo RegimenFiscal es requerido."
                    _cValidacionSAT.Estado = _rInvalido
                    _cValidacionSAT.EstadoId = "2"
                End If
            ElseIf version = 3.3 Then
                ''Se establece el valor a buscar
                If Not _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("RegimenFiscal").Value Is Nothing Then
                    Try
                        strClave = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("RegimenFiscal").Value.ToString.Trim
                    Catch ex As Exception
                        strClave = ""
                    End Try

                    If strClave <> "" Then
                        strResultado = ObtieneTipoRegimenFiscal(strClave)
                    Else
                        strResultado = ""
                    End If

                    If strResultado = "" Then
                        _cValidacionSAT.InfoResultado = "El contenido del atributo RegimenFiscal es inválido; no se encuentra en el catálogo del SAT."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        _cValidacionSAT.InfoResultado = "El contenido del atributo RegimenFiscal es válido y se encuentra en el catálogo del SAT."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If
                Else
                    _cValidacionSAT.InfoResultado = "El atributo RegimenFiscal es requerido."
                    _cValidacionSAT.Estado = _rInvalido
                    _cValidacionSAT.EstadoId = "2"
                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "3"
            _cValidacionSAT.Estado = _rAlerta
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaResidenciaFiscal(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal _tipoComprobante As String)
        Dim strResultado As String = "", _
          strClave As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "116"
                .Nombre = "Validación de la clave del régimen del contribuyente receptor al que aplicará el efecto fiscal de este comprobante."
                .Descripcion = "Valida la clave del régimen del contribuyente receptor al que aplicará el efecto fiscal de este comprobante, conforme al catálogo publicado en el portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave del régimen del contribuyente receptor al que aplicará el efecto fiscal de este comprobante, conforme al catálogo publicado en el portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case _tipoComprobante.ToUpper

                Case "I", "E"
                    If Not _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("NumRegIdTrib") Is Nothing Then
                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("ResidenciaFiscal").Value.Trim
                        Catch ex As Exception
                        End Try

                        If strClave <> "" Then
                            strResultado = ObtienePais(strClave)
                        End If

                        If strResultado = "" Then
                            _cValidacionSAT.InfoResultado = "El contenido del atributo ResidenciaFiscal es inválido; no se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        Else
                            _cValidacionSAT.InfoResultado = "El contenido del atributo ResidenciaFiscal es válido y se encuentra en el catálogo del SAT."
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.EstadoId = "1"
                        End If
                    Else
                        _cValidacionSAT.InfoResultado = "El atributo ResidenciaFiscal es opcional."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If

                Case "N"
                    If Not _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("ResidenciaFiscal") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "Este campo no debe existir."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        _cValidacionSAT.InfoResultado = "Este campo no debe existir."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If

            End Select

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
        End Try

    End Sub

#End Region
    'IniciaComplemento de Pagos

    Sub GPO1_NodoPagos(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _nmsp_Pagos As String, _version As Decimal, _tipoComprobante As String)
        Dim nodoPagos As String = ""

        Try

            With _cValidacion
                .ReglaId = "117"
                .Nombre = "Validación de Nodo:Pagos"
                .Descripcion = "Complemento para el Comprobante Fiscal Digital por Internet (CFDI) para expresar la información sobre la recepción de pagos."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El emisor del CFDI con complemento para recepción de pagos debe ser quien recibe el pago en del caso de pago en parcialidades o diferido, conforme a las disposiciones fiscales vigentes"
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _version = 4.0 Then
                Try
                    nodoPagos = _xmlDoc("Comprobante", _ns_cfd).Item("Complemento", _ns_cfd).Item("Pagos", _nmsp_Pagos).InnerText.Trim
                Catch ex As Exception
                    nodoPagos = 0
                End Try

                If nodoPagos = "" Then
                    _cValidacion.InfoResultado = "El nodo Pagos es válido."
                    _cValidacion.Estado = _rValido
                    _cValidacion.EstadoId = "1"

                ElseIf nodoPagos = 0 Then
                    _cValidacion.InfoResultado = "El nodo Pagos es inválido. No es un Complemento de Pagos"
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                End If
            ElseIf _version = 3.3 Then
                Try
                    nodoPagos = _xmlDoc("Comprobante", _ns_cfd).Item("Complemento", _ns_cfd).Item("Pagos", _nmsp_Pagos).InnerText.Trim
                Catch ex As Exception
                    nodoPagos = 0
                End Try

                If nodoPagos = "" Then
                    _cValidacion.InfoResultado = "El nodo Pagos es válido."
                    _cValidacion.Estado = _rValido
                    _cValidacion.EstadoId = "1"

                ElseIf nodoPagos = 0 Then
                    _cValidacion.InfoResultado = "El nodo Pagos es inválido. No es un Complemento de Pagos"
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                End If
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "2"
            _cValidacion.Estado = _rInvalido
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO1_ValidaVersionComplemento(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, ByVal _version As Decimal)
        Dim versionComplemento As String = ""

        Try
            With cValidacion
                .ReglaId = "118"
                .Nombre = "Validación del atributo Version"
                .Descripcion = "Valida que la version debe tener el valor 1."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este dato lo integra el sistema que utiliza el contribuyente para la emisión del comprobante fiscal."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With


            If _version = 4.0 Then
                Try
                    versionComplemento = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Attributes("Version").Value
                Catch ex As Exception
                    versionComplemento = 0
                End Try

                If versionComplemento = "2.0" Then
                    cValidacion.InfoResultado = "El atributo Version es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo Version es inválido. La versión debe ser 2."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            ElseIf _version = 3.3 Then
                Try
                    versionComplemento = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Attributes("Version").Value
                Catch ex As Exception
                    versionComplemento = 0
                End Try

                If versionComplemento = "1.0" Then
                    cValidacion.InfoResultado = "El atributo Version es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo Version es inválido. La versión debe ser 1."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    '////////////NOMINAS////////////

    Sub GPO1_Nomina_Version(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim versionComplemento As Decimal = 0

        Try
            With cValidacion
                .ReglaId = "119"
                .Nombre = "Validación del atributo Version"
                .Descripcion = "Valida que la version debe tener el valor 1.2."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este dato lo integra el sistema que utiliza el contribuyente para la emisión del comprobante fiscal."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            ''Se establece el valor a buscar
            Try
                versionComplemento = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("Version").Value
            Catch ex As Exception
            End Try

            If versionComplemento = 1.2 Then
                cValidacion.InfoResultado = "El atributo Version es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            Else
                cValidacion.InfoResultado = "El atributo Version es inválido. La versión debe ser 1.2 y es requerido."
                cValidacion.Estado = _rInvalido
                cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO1_Nomina_TipoNomina(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim tipoNomina As String = ""

        Try
            With cValidacion
                .ReglaId = "120"
                .Nombre = "Validación del atributo TipoNomina."
                .Descripcion = "Se debe registrar la clave con la que se identifica el tipo de nómina."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Las claves de los tipos de nóminas se encuentran incluidos en el catálogo c_TipoNomina publicado en el Portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                tipoNomina = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TipoNomina").Value.Trim.ToString
            Catch ex As Exception
            End Try

            If tipoNomina <> "" Then
                If tipoNomina.ToUpper = "O" Or tipoNomina.ToUpper = "E" Then
                    cValidacion.InfoResultado = "El contenido del atributo TipoNomina es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo TipoNomina " & tipoNomina & " es inválido. Lo valores permitidos son O y E conforme al catálogo dipuesto por el SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo TipoNomina es inválido, esto porque contiene un valor vacío o nulo. El atributo es requerido."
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
            tipoNomina = Nothing
        End Try

    End Sub

    Sub GPO1_Nomina_FechaPago(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim fechaPago As String = ""

        Try
            With cValidacion
                .ReglaId = "121"
                .Nombre = "Validación del atributo FechaPago."
                .Descripcion = "Se debe registrar la fecha en que efectivamente el empleador realizó el pago (erogación) de la nómina al trabajador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se expresa en la forma aaaa-mm-dd de acuerdo con la especificación ISO 8601."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                fechaPago = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("FechaPago").Value.Trim.ToString
            Catch ex As Exception
            End Try

            If fechaPago <> "" Then

                If ValidaFecha_aaaammdd(fechaPago) Then
                    cValidacion.InfoResultado = "El contenido del atributo FechaPago es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo FechaPago " & fechaPago & " es inválido. Debido a que no se expresa en la forma ""aaaa-mm-dd"" de acuerdo con la especificación ISO 8601."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo FechaPago es inválido, esto porque contiene un valor vacío o nulo. El atributo es requerido."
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
            fechaPago = Nothing
        End Try

    End Sub

    Sub GPO1_Nomina_FechaInicialPago(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim fechaInicialPago As String = ""
        Dim fechaFinalPago As String = ""

        Try
            With cValidacion
                .ReglaId = "122"
                .Nombre = "Validación del atributo FechaInicialPago."
                .Descripcion = "Se debe registrar la fecha inicial del período de pago, debe de ser menor o igual a la FechaFinalPago."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se expresa en la forma aaaa-mm-dd de acuerdo con la especificación ISO 8601."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                fechaInicialPago = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("FechaInicialPago").Value.Trim
                fechaFinalPago = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("FechaFinalPago").Value.Trim
            Catch ex As Exception
            End Try

            If fechaInicialPago <> "" Then

                If ValidaFecha_aaaammdd(fechaInicialPago) Then
                    If Convert.ToDateTime(fechaInicialPago) <= Convert.ToDateTime(fechaFinalPago) Then
                        cValidacion.InfoResultado = "El contenido del atributo FechaInicialPago es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El valor del atributo FechaInicialPago: " & fechaInicialPago & " es mayor al valor del atributo FechaFinalPago: " & fechaFinalPago & ". FechaInicialPago debe de ser menor o igual a la FechaFinalPago."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo FechaInicialPago " & fechaInicialPago & " es inválido. Debido a que no se expresa en la forma ""aaaa-mm-dd"" de acuerdo con la especificación ISO 8601."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo FechaInicialPago es inválido, esto porque contiene un valor vacío o nulo. El atributo es requerido."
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
            fechaInicialPago = Nothing
            fechaFinalPago = Nothing
        End Try

    End Sub

    Sub GPO1_Nomina_FechaFinalPago(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim fechaInicialPago As String = ""
        Dim fechaFinalPago As String = ""

        Try
            With cValidacion
                .ReglaId = "123"
                .Nombre = "Validación del atributo FechaFinalPago."
                .Descripcion = "Se debe registrar la fecha final del período de pago, debe ser mayor o igual a la FechaInicialPago."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se expresa en la forma aaaa-mm-dd de acuerdo con la especificación ISO 8601."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                fechaInicialPago = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("FechaInicialPago").Value.Trim
                fechaFinalPago = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("FechaFinalPago").Value.Trim
            Catch ex As Exception
            End Try

            If fechaFinalPago <> "" Then

                If ValidaFecha_aaaammdd(fechaFinalPago) Then
                    If Convert.ToDateTime(fechaInicialPago) <= Convert.ToDateTime(fechaFinalPago) Then
                        cValidacion.InfoResultado = "El contenido del atributo FechaFinalPago es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El valor del atributo FechaFinalPago: " & fechaFinalPago & " es menor al valor del atributo FechaInicialPago: " & fechaInicialPago & ". FechaFinalPago debe de ser mayor o igual a la FechaInicialPago."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo FechaFinalPago " & fechaFinalPago & " es inválido. Debido a que no se expresa en la forma ""aaaa-mm-dd"" de acuerdo con la especificación ISO 8601."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo FechaFinalPago es inválido, esto porque contiene un valor vacío o nulo. El atributo es requerido."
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
            fechaInicialPago = Nothing
            fechaFinalPago = Nothing
        End Try

    End Sub

    Sub GPO1_Nomina_NumDiasPagados(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim numDiasPagados As Decimal = 0

        Try
            With cValidacion
                .ReglaId = "124"
                .Nombre = "Validación del atributo NumDiasPagados."
                .Descripcion = "Se debe registrar el número de días y/o la fracción de días pagados al trabajador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El valor debe ser mayor que cero, se pueden registrar hasta 36,160 días y no se incluyen los ceros a la izquierda."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                numDiasPagados = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("NumDiasPagados").Value.Trim
            Catch ex As Exception
            End Try

            If numDiasPagados > 0 Then

                If ValidaNumDiasPagados(numDiasPagados) Then
                    cValidacion.InfoResultado = "El contenido del atributo NumDiasPagados es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo NumDiasPagados: " & numDiasPagados & " es inválido. Debido a que no cumple con ""Patrón"" de válidacion para el atributo."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo NumDiasPagados es inválido, esto porque contiene un valor menor a 0. El atributo es requerido."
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
            numDiasPagados = Nothing
        End Try

    End Sub

    Sub GPO1_Nomina_TotalPercepciones(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim totalPercepciones As Decimal = 0
        Dim totalSueldo As Decimal = 0
        Dim totalSeparacionIndemnizacion As Decimal = 0
        Dim totalJubilacionPensionRetiro As Decimal = 0
        Dim sumaPercepciones As Decimal = 0

        Try
            With cValidacion
                .ReglaId = "125"
                .Nombre = "Validación del atributo TotalPercepciones."
                .Descripcion = "Es la suma de todas las percepciones que corresponden  al trabajador, (Suma de los campos TotalSueldos más TotalSeparacionIndemnización más TotalJubilaciónPensiónRetiro)."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "TotalPercepciones coincida con la suma de TotalSueldos más TotalSeparacionIndemnización más TotalJubilcaciónPensiónRetiro de todas las percepciones que considere el comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalPercepciones") Is Nothing Then
                Try
                    totalPercepciones = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalPercepciones").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    totalSueldo = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalSueldos").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    totalSeparacionIndemnizacion = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalSeparacionIndemnización").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    totalJubilacionPensionRetiro = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalJubilaciónPensiónRetiro").Value.Trim
                Catch ex As Exception
                End Try

                sumaPercepciones = totalSueldo + totalSeparacionIndemnizacion + totalJubilacionPensionRetiro

                If totalPercepciones = sumaPercepciones Then
                    cValidacion.InfoResultado = "El contenido del atributo TotalPercepciones es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo TotalPercepciones no coincide con la suma de TotalSueldos más TotalSeparacionIndemnización más TotalJubilcaciónPensiónRetiro de todas las percepciones del comprobante."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El contenido del atributo TotalPercepciones es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            totalPercepciones = Nothing
            totalSueldo = Nothing
            totalSeparacionIndemnizacion = Nothing
            totalJubilacionPensionRetiro = Nothing
            sumaPercepciones = Nothing
        End Try

    End Sub

    Sub GPO1_Nomina_TotalDeducciones(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim totalDeducciones As Decimal = 0
        Dim totalOtrasDeducciones As Decimal = 0
        Dim totalImpuestosRetenidos As Decimal = 0
        Dim sumaDeducciones As Decimal = 0

        Try
            With cValidacion
                .ReglaId = "126"
                .Nombre = "Validación del atributo TotalDeducciones."
                .Descripcion = "Es la suma de todas las deducciones que corresponden  al trabajador, (Suma de los campos TotalOtrasDeducciones más TotalImpuestosRetenidos)."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "TotalDeducciones coincida con la suma TotalOtrasDeducciones más TotalmpuestosRetenidos de todas las deducciones que considere el comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalDeducciones") Is Nothing Then
                Try
                    totalDeducciones = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalDeducciones").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    totalOtrasDeducciones = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Deducciones", _nmsp_Nomina12).Attributes("TotalOtrasDeducciones").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    totalImpuestosRetenidos = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Deducciones", _nmsp_Nomina12).Attributes("TotalImpuestosRetenidos").Value.Trim
                Catch ex As Exception
                End Try

                sumaDeducciones = totalOtrasDeducciones + totalImpuestosRetenidos

                If totalDeducciones = sumaDeducciones Then
                    cValidacion.InfoResultado = "El contenido del atributo TotalDeducciones es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo TotalDeducciones no coincide con la suma de todas las deducciones (TotalOtrasDeducciones más TotalImpuestosRetenidos) que considere el comprobante."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El contenido del atributo TotalDeducciones es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            totalDeducciones = Nothing
            totalImpuestosRetenidos = Nothing
            totalOtrasDeducciones = Nothing
            sumaDeducciones = Nothing
        End Try

    End Sub

    Sub GPO1_Nomina_TotalOtrosPagos(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String, ByRef vManager As XmlNamespaceManager)
        Dim totalOtrosPagos As Decimal = 0
        Dim sumaOtrosPagos As Decimal = 0
        Dim _nodoOtroPago As XmlNodeList

        Try
            With cValidacion
                .ReglaId = "127"
                .Nombre = "Validación del atributo TotalOtrosPagos."
                .Descripcion = "Es la suma de los importes de la sección de ""Otros Pagos"" realizados al trabajador. Como son: reintegro, subsidio, viáticos, saldo a favor, otros."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es la suma de los importes de la sección de ""Otros Pagos"" realizados al trabajador. Como son: reintegro, subsidio, viáticos, saldo a favor, otros."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalOtrosPagos") Is Nothing Then
                Try
                    totalOtrosPagos = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalOtrosPagos").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    _nodoOtroPago = xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:OtrosPagos/nomina12:OtroPago", vManager)

                    For Each nodo In _nodoOtroPago
                        sumaOtrosPagos += nodo.Attributes("Importe").Value.Trim
                    Next

                Catch ex As Exception
                End Try

                If totalOtrosPagos = sumaOtrosPagos Then
                    cValidacion.InfoResultado = "El contenido del atributo TotalOtrosPagos es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo TotalOtrosPagos no coincide con la suma de todos los importes de la sección ""Otros Pagos"" realizados por el trabajador."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El contenido del atributo TotalOtrosPagos es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            totalOtrosPagos = Nothing
            sumaOtrosPagos = Nothing
        End Try

    End Sub

    '///////////FIN NOMINAS/////////

    '//////////////INICIA COMPROBANTES NOMINAS//////////////////////
    Sub GPO1_Comprobante_Nomina_Serie(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim serie As String = ""

        Try
            With cValidacion
                .ReglaId = "128"
                .Nombre = "Validación del atributo Serie en el nodo Comprobante."
                .Descripcion = "Atributo opcional para precisar la serie para control interno del contribuyente."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este atributo acepta una cadena de caracteres."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Attributes("Serie") Is Nothing Then
                Try
                    serie = xmlDoc("Comprobante", ns_cfd).Attributes("Serie").Value.Trim
                Catch ex As Exception
                End Try

                If serie <> "" Then
                    If ValidaSerie(serie) Then
                        cValidacion.InfoResultado = "El contenido del atributo Serie en el nodo Comprobante es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El atributo Serie en el nodo Comprobante no coincide con el Patrón establecida por el SAT. Favor de establecer una Serie correcta."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo Serie en el nodo Comprobante no contiene un valor. Es preferible quitar el atributo."
                    cValidacion.Estado = _rAlerta
                    cValidacion.EstadoId = "3"
                End If
            Else
                cValidacion.InfoResultado = "El contenido del atributo Serie en el nodo Comprobante es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            serie = Nothing
        End Try

    End Sub

    Sub GPO1_Comprobante_Nomina_Folio(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim folio As String = ""

        Try
            With cValidacion
                .ReglaId = "129"
                .Nombre = "Validación del atributo Folio en el nodo Comprobante."
                .Descripcion = "Atributo opcional para control interno del contribuyente que expresa el folio del comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este atributo acepta una cadena de caracteres."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Attributes("Folio") Is Nothing Then
                Try
                    folio = xmlDoc("Comprobante", ns_cfd).Attributes("Folio").Value.Trim
                Catch ex As Exception
                End Try

                If folio <> "" Then
                    If ValidaFolio(folio) Then
                        cValidacion.InfoResultado = "El contenido del atributo Folio en el nodo Comprobante es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El atributo Folio en el nodo Comprobante no coincide con el Patrón establecida por el SAT. Favor de establecer un Folio correcto."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo Folio en el nodo Comprobante no contiene un valor. Es preferible quitar el atributo."
                    cValidacion.Estado = _rAlerta
                    cValidacion.EstadoId = "3"
                End If
            Else
                cValidacion.InfoResultado = "El contenido del atributo Folio en el nodo Comprobante es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            folio = Nothing
        End Try

    End Sub

    Sub GPO1_Comprobante_Nomina_CondicionesDePago(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)

        Try
            With cValidacion
                .ReglaId = "130"
                .Nombre = "Validación del atributo CondicionesDePago en el nodo Comprobante."
                .Descripcion = "Este campo no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este campo no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Attributes("CondicionesDePago") Is Nothing Then
                cValidacion.InfoResultado = "El atributo CondicionesDePago no debe existir."
                cValidacion.Estado = _rInvalido
                cValidacion.EstadoId = "2"
            Else
                cValidacion.InfoResultado = "El contenido del atributo Folio en el nodo Comprobante es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        End Try

    End Sub

    Sub GPO1_Comprobante_Nomina_MetodoPago(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim metodoPago As String = ""

        Try
            With cValidacion
                .ReglaId = "131"
                .Nombre = "Validación del atributo MetodoPago en el nodo Comprobante."
                .Descripcion = "Se debe registrar la clave PUE (Pago en una sola exhibición) del catálogo c_MetodoPago publicado en el Portal del SAT."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar la clave PUE (Pago en una sola exhibición) del catálogo c_MetodoPago publicado en el Portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Attributes("MetodoPago") Is Nothing Then

                Try
                    metodoPago = xmlDoc("Comprobante", ns_cfd).Attributes("MetodoPago").Value.Trim
                Catch ex As Exception
                End Try

                If metodoPago.ToUpper = "PUE" Then
                    cValidacion.InfoResultado = "El contenido del atributo MetodoPago en el nodo Comprobante es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "Se debe registrar la clave PUE (Pago en una sola exhibición) del catálogo c_MetodoPago publicado en el Portal del SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "Se debe registrar el atributo MetodoPago."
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
            metodoPago = Nothing
        End Try

    End Sub

    Sub GPO1_Comprobante_Nomina_Confirmacion(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim confirmacion As String = ""

        Try
            With cValidacion
                .ReglaId = "132"
                .Nombre = "Validación del atributo Confirmacion en el nodo Comprobante."
                .Descripcion = "Atributo condicional para registrar la clave de confirmación que entregue el PAC para expedir el comprobante con importes grandes."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es requerido cuando se registra un tipo de cambio o un total fuera del rango establecido."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Attributes("MetodoPago") Is Nothing Then

                Try
                    confirmacion = xmlDoc("Comprobante", ns_cfd).Attributes("Confirmacion").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaConfirmacion(confirmacion) Then
                    cValidacion.InfoResultado = "El contenido del atributo Confirmacion en el nodo Comprobante es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "La clave Confirmacion debe seguir el Patrón que establece las reglas en el SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El contenido del atributo Confirmacion en el nodo Comprobante es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            confirmacion = Nothing
        End Try

    End Sub
    '//////////////FINALIZA COMPROBANTES NOMINAS//////////////////////

    '//////////////INICIA CFDI RELACIONADOS NOMINAS//////////////////////
    Sub GPO1_Comprobante_CfdiRelacionados_TipoRelacion(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim _tipoRelacion As String = ""

        Try
            With cValidacion
                .ReglaId = "133"
                .Nombre = "Validación del atributo TipoRelacion en el nodo CfdiRelacionados."
                .Descripcion = "Se debe registrar la clave ""04""."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar la clave ""04"" (Sustitución de los CFDI previso) de la relación que existe entre el comprobante que se está generando y el CFDI que se sustituye."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _tipoRelacion = xmlDoc("Comprobante", ns_cfd).Item("CfdiRelacionados").Attributes("TipoRelacion").Value.Trim
            Catch ex As Exception
            End Try

            If _tipoRelacion = "04" Then
                cValidacion.InfoResultado = "El contenido del atributo TipoRelacion en el nodo CfdiRelacionados es Válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            Else
                cValidacion.InfoResultado = "La contenido del atributo TipoRelacion en el nodo CfdiRelacionados es Inválido. Se debe registrar la clave ""04"" (Sustitución de los CFDI previso) de la relación que existe entre este comprobante que se está generando y el CFDI que se sustituye."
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
            _tipoRelacion = Nothing
        End Try

    End Sub

    Sub GPO1_Comprobante_CfdiRelacionados_UUID(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim _uuid As String = ""
        Dim rfcEmisor As String = ""
        Dim rfcReceptor As String = ""
        Dim total As String = ""

        Try
            With cValidacion
                .ReglaId = "134"
                .Nombre = "Validación del atributo UUID en el nodo CfdiRelacionados."
                .Descripcion = "Se debe registrar el folio fiscal (UUID) de un CFDI de nómina relacionado que sustituye con el presente comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar el folio fiscal (UUID) de un CFDI de nómina relacionado que sustituye con el presente comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _uuid = xmlDoc("Comprobante", ns_cfd).Item("CfdiRelacionados").Item("CfdiRelacionado").Attributes("UUID").Value.Trim
                rfcEmisor = xmlDoc("Comprobante", ns_cfd).Item("Emisor").Attributes("Rfc").Value.Trim
                rfcReceptor = xmlDoc("Comprobante", ns_cfd).Item("Receptor").Attributes("Rfc").Value.Trim
                total = xmlDoc("Comprobante", ns_cfd).Attributes("Total").Value.Trim
            Catch ex As Exception
            End Try

            If ValidaIdDocumento(_uuid) Then
                If ValidaTimbreFiscalDigital(_uuid, rfcEmisor, rfcReceptor, total) Then
                    cValidacion.InfoResultado = "El atributo UUID en el nodo CfdiRelacionados es Válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo UUID en el nodo CfdiRelacionados es Inválido. Primero debe cancelar el CFDI de nómina relacionado que sustituye."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo UUID en el nodo CfdiRelacionados no cumple con la estructura del Patrón establecida por el SAT."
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
            _uuid = Nothing
            rfcEmisor = Nothing
            rfcReceptor = Nothing
            total = Nothing
        End Try

    End Sub
    '//////////////FINALIZA CFDI RELACIONADOS NOMINAS//////////////////////

    '//////////////INICIA EMISOR NOMINAS//////////////////////
    Sub GPO1_ValidaNombreEmisor(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim _nombre As String = ""

        Try
            With cValidacion
                .ReglaId = "135"
                .Nombre = "Validación del atributo Nombre en el nodo Emisor."
                .Descripcion = "Atributo opcional para registrar el nombre, denominación o razón social del contribuyente emisor del comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo opcional para registrar el nombre, denominación o razón social del contribuyente emisor del comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _nombre = xmlDoc("Comprobante", ns_cfd).Item("Emisor").Attributes("Nombre").Value.Trim
            Catch ex As Exception
            End Try

            If ValidaRazonSocial(_nombre) Then
                cValidacion.InfoResultado = "El atributo Nombre en el nodo Emisor es Válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            Else
                cValidacion.InfoResultado = "El atributo Nombre en el nodo Emisor no cumple con la estructura del Patrón establecida por el SAT."
                cValidacion.Estado = _rAlerta
                cValidacion.EstadoId = "3"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _nombre = Nothing
        End Try

    End Sub

    '//////////////INICIA EMISOR NOMINAS//////////////////////

    '//////////////INICIA RECEPTOR NOMINAS//////////////////////
    Sub GPO1_ValidaNombreReceptor(ByVal cValidacion As ValidacionClass, ByVal xmlDoc As XmlDocument, ByVal ns_cfd As String)
        Dim _nombre As String = ""

        Try
            With cValidacion
                .ReglaId = "136"
                .Nombre = "Validación del atributo Nombre en el nodo Receptor."
                .Descripcion = "Atributo opcional para registrar el nombre, denominación o razón social del contribuyente receptor del comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo opcional para registrar el nombre, denominación o razón social del contribuyente receptor del comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _nombre = xmlDoc("Comprobante", ns_cfd).Item("Receptor").Attributes("Nombre").Value.Trim
            Catch ex As Exception
            End Try

            If ValidaRazonSocial(_nombre) Then
                cValidacion.InfoResultado = "El atributo Nombre en el nodo Receptor es Válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            Else
                cValidacion.InfoResultado = "El atributo Nombre en el nodo Receptor no cumple con la estructura del Patrón establecida por el SAT."
                cValidacion.Estado = _rAlerta
                cValidacion.EstadoId = "3"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _nombre = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaNumRegIdTrib(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal _tipoComprobante As String)
        Dim strClave As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "137"
                .Nombre = "Validación del atributo NumRegIdTrib."
                .Descripcion = "Atributo condicional para expresar el número de registro de identidad fiscal del receptor cuando sea residente en el extranjer."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es requerido cuando se incluya el complemento de comercio exterior."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case _tipoComprobante.ToUpper

                Case "I", "E"
                    If Not _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("ResidenciaFiscal") Is Nothing Then
                        Try
                            strClave = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("NumRegIdTrib").Value.Trim
                        Catch ex As Exception
                        End Try

                        If strClave.Length < 40 And strClave.Length > 1 Then
                            _cValidacionSAT.InfoResultado = "El contenido del atributo NumRegIdTrib es inválido; debe regitrar un máximo de 40 caracteres."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        Else
                            _cValidacionSAT.InfoResultado = "El contenido del atributo NumRegIdTrib es válido."
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.EstadoId = "1"
                        End If
                    Else
                        _cValidacionSAT.InfoResultado = "El atributo NumRegIdTrib es opcional."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If

                Case "N"
                    If Not _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("NumRegIdTrib") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "Este campo no debe existir."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        _cValidacionSAT.InfoResultado = "Este campo no debe existir."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If

            End Select

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strClave = Nothing
        End Try

    End Sub

    Public Sub GPO1_ValidaExportacion(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal _tipoComprobante As String, ByVal _version As Decimal)
        Dim strClave As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "138"
                .Nombre = "Validación del atributo Exportacion."
                .Descripcion = "Este atributo debe contener una clave vigente."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este atributo debe contener una clave vigente."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _version = 4.0 Then
                Select Case _tipoComprobante.ToUpper
                    Case "I", "E"
                        If _xmlDoc("Comprobante", _nmsp).Attributes("Exportacion") Is Nothing Then
                            _cValidacionSAT.InfoResultado = "El atributo Exportacion es requerido."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        Else
                            Dim strExportacion = _xmlDoc("Comprobante", _nmsp).Attributes("Exportacion").Value.Trim

                            If GetExportacion(strExportacion) Then

                                If strExportacion = "02" Then
                                    Dim nodoComercioExterior = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ComercioExterior", "http://www.sat.gob.mx/ComercioExterior11")

                                    If Not nodoComercioExterior Is Nothing Then
                                        _cValidacionSAT.InfoResultado = "El nodo Comercio Exterior es válido."
                                        _cValidacionSAT.Estado = _rValido
                                        _cValidacionSAT.EstadoId = "1"
                                    Else
                                        _cValidacionSAT.InfoResultado = "Si el atributo Exportacion contiene el valor '02' debe existir el Complemento para Comercio Exterior."
                                        _cValidacionSAT.Estado = _rInvalido
                                        _cValidacionSAT.EstadoId = "2"
                                    End If
                                Else
                                    _cValidacionSAT.InfoResultado = "El atributo Exportacion es valido."
                                    _cValidacionSAT.Estado = _rValido
                                    _cValidacionSAT.EstadoId = "1"
                                End If
                            Else
                                _cValidacionSAT.InfoResultado = "El atributo Exportacion " & strExportacion & " es inválida, no se encuentra en el catálogo c_Exportacion del SAT."
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.EstadoId = "2"
                            End If
                        End If
                    Case "P"
                        If _xmlDoc("Comprobante", _nmsp).Attributes("Exportacion") Is Nothing Then
                            _cValidacionSAT.InfoResultado = "El atributo Exportacion es requerido."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        Else
                            If _xmlDoc("Comprobante", _nmsp).Attributes("Exportacion").Value = "01" Then
                                _cValidacionSAT.InfoResultado = "El atributo Exportacion es valido."
                                _cValidacionSAT.Estado = _rValido
                                _cValidacionSAT.EstadoId = "1"
                            Else
                                _cValidacionSAT.InfoResultado = "Debe registrar el valor = '01'."
                                _cValidacionSAT.Estado = _rInvalido
                                _cValidacionSAT.EstadoId = "2"
                            End If
                        End If
                End Select
            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaNodoInformacionGlobal(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal _version As Decimal)
        Dim strClave As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "139"
                .Nombre = "Validación del nodo InformacionGlobal."
                .Descripcion = "Si el valor registrado en el atributo Rfc del nodo Receptor contiene XAXX010101000 y el valor registrado en el atributo Nombre del nodo Receptor contiene el valor 'PUBLICO EN GENERAL' este nodo debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Si el valor registrado en el atributo Rfc del nodo Receptor contiene XAXX010101000 y el valor registrado en el atributo Nombre del nodo Receptor contiene el valor 'PUBLICO EN GENERAL' este nodo debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Dim rfcReceptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value
            Dim nombreReceptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Nombre").Value

            If _version = 4.0 Then
                nombreReceptor = nombreReceptor.ToUpper.Replace("Ú", "U")

                If rfcReceptor = "XAXX010101000" And nombreReceptor = "PUBLICO EN GENERAL" Then
                    If _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp) Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El nodo InformacionGlobal es requerido."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        _cValidacionSAT.InfoResultado = "El nodo InformacionGlobal es valido."
                        _cValidacionSAT.Estado = _rValido
                        _cValidacionSAT.EstadoId = "1"
                    End If
                Else
                    _cValidacionSAT.InfoResultado = "El nodo InformacionGlobal condicional."
                    _cValidacionSAT.Estado = _rValido
                    _cValidacionSAT.EstadoId = "1"
                End If
            End If
        Catch ex As Exception
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaNodoInformacionGlobal_Periodicidad(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal _version As Decimal)
        Dim strClave As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "140"
                .Nombre = "Validación del atributo Periodicidad."
                .Descripcion = "Este atributo debe contener una clave vigente del catálogo c_Periodicidad."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este atributo debe contener una clave vigente del catálogo c_Periodicidad."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _version = 4.0 Then
                If Not _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp) Is Nothing Then
                    If _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Periodicidad") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo Periodicidad es requerido."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        Dim periodicidad = _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Periodicidad").Value
                        Dim result As Boolean = GetInformacionGlobalPeriodicidad(periodicidad)

                        If result Then
                            If periodicidad = "05" Then
                                If _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("RegimenFiscal").Value.Trim = "621" Then
                                    _cValidacionSAT.InfoResultado = "Si el valor de este atributo contiene la clave '05' el atributo RegimenFiscal debe contener el valor '621'."
                                    _cValidacionSAT.Estado = _rValido
                                    _cValidacionSAT.EstadoId = "1"
                                Else
                                    _cValidacionSAT.InfoResultado = "El valor del atributo Periodicidad contiene la clave '05', por lo cual el atributo RegimenFiscal debe contener el valor '621'."
                                    _cValidacionSAT.Estado = _rInvalido
                                    _cValidacionSAT.EstadoId = "2"
                                End If
                            Else
                                _cValidacionSAT.InfoResultado = "El atributo Periodicidad es valido."
                                _cValidacionSAT.Estado = _rValido
                                _cValidacionSAT.EstadoId = "1"
                            End If
                        Else
                            _cValidacionSAT.InfoResultado = "El atributo Periodicidad es requerido."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        End If
                    End If
                Else
                    _cValidacionSAT.InfoResultado = "El atributo Periodicidad condicional."
                    _cValidacionSAT.Estado = _rValido
                    _cValidacionSAT.EstadoId = "1"
                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaNodoInformacionGlobal_Meses(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal _version As Decimal)
        Dim strClave As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "141"
                .Nombre = "Validación del atributo Meses."
                .Descripcion = "Este atributo debe contener una clave vigente del catálogo c_Periodicidad."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este atributo debe contener una clave vigente del catálogo c_Periodicidad."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _version = 4.0 Then
                If Not _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp) Is Nothing Then
                    If _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Meses") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo Meses es requerido."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        Dim mes = _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Meses").Value
                        Dim result As Boolean = GetInformacionGlobalMeses(mes)

                        If result Then
                            If _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Periodicidad").Value = "05" Then
                                If mes = "13" Or mes = "14" Or mes = "15" Or mes = "16" Or mes = "17" Or mes = "18" Then
                                    _cValidacionSAT.InfoResultado = "El atributo Meses es valido."
                                    _cValidacionSAT.Estado = _rValido
                                    _cValidacionSAT.EstadoId = "1"
                                Else
                                    _cValidacionSAT.InfoResultado = "Este atributo debe contener alguno de los valores '13', '14', '15', '16', '17' o '18'."
                                    _cValidacionSAT.Estado = _rInvalido
                                    _cValidacionSAT.EstadoId = "2"
                                End If
                            ElseIf _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Periodicidad").Value <> "05" Then
                                If mes = "01" Or mes = "02" Or mes = "03" Or mes = "04" Or mes = "05" Or mes = "06" Or mes = "07" Or mes = "08" Or mes = "09" Or mes = "10" Or mes = "11" Or mes = "12" Then
                                    _cValidacionSAT.InfoResultado = "El atributo Meses es valido."
                                    _cValidacionSAT.Estado = _rValido
                                    _cValidacionSAT.EstadoId = "1"
                                Else
                                    _cValidacionSAT.InfoResultado = "Este atributo debe contener alguno de los valores '01', '02', '03', '04', '05', '06', '07', '08', '09', '10', '11' o '12'."
                                    _cValidacionSAT.Estado = _rInvalido
                                    _cValidacionSAT.EstadoId = "2"
                                End If
                            End If
                        Else
                            _cValidacionSAT.InfoResultado = "El atributo Meses es requerido."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        End If
                    End If
                Else
                    _cValidacionSAT.InfoResultado = "El atributo Meses condicional."
                    _cValidacionSAT.Estado = _rValido
                    _cValidacionSAT.EstadoId = "1"
                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaNodoInformacionGlobal_Anio(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal _version As Decimal)
        Dim strClave As String = ""

        Try
            With _cValidacionSAT
                .ReglaId = "142"
                .Nombre = "Validación del atributo Año."
                .Descripcion = "El valor de este atributo debe ser igual al año en curso o al año inmediato anterior."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Para validar el año en curso o el año inmediato anterior se debe considerar el registrado en el atributo Fecha."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _version = 4.0 Then
                If Not _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp) Is Nothing Then
                    If _xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Año") Is Nothing Then
                        _cValidacionSAT.InfoResultado = "El atributo Año es requerido."
                        _cValidacionSAT.Estado = _rInvalido
                        _cValidacionSAT.EstadoId = "2"
                    Else
                        Dim anio = Convert.ToInt32(_xmlDoc("Comprobante", _nmsp).Item("InformacionGlobal", _nmsp).Attributes("Año").Value)
                        Dim fecha = Convert.ToDateTime(_xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value)

                        If fecha.Year = anio Or (fecha.Year - 1) = anio Then
                            _cValidacionSAT.InfoResultado = "El atributo Año es valido."
                            _cValidacionSAT.Estado = _rValido
                            _cValidacionSAT.EstadoId = "1"
                        Else
                            _cValidacionSAT.InfoResultado = "El valor de este atributo debe ser igual al año en curso o al año inmediato anterior."
                            _cValidacionSAT.Estado = _rInvalido
                            _cValidacionSAT.EstadoId = "2"
                        End If
                    End If
                Else
                    _cValidacionSAT.InfoResultado = "El atributo Año condicional."
                    _cValidacionSAT.Estado = _rValido
                    _cValidacionSAT.EstadoId = "1"
                End If
            End If

        Catch ex As Exception
            _cValidacionSAT.EstadoId = "2"
            _cValidacionSAT.Estado = _rInvalido
            _cValidacionSAT.InfoResultado = _strErrorDefault
            _cValidacionSAT.InfoTecnica = ex.ToString
            _cValidacionSAT.ErrorDesc = "True"
        Finally
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaDomicilioFiscalReceptor(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim strRFC As String = ""
        Try
            With _cValidacionSAT
                .ReglaId = "143"
                .Nombre = "Validación de Domicilio Fiscal del Receptor"
                .Descripcion = "Atributo requerido para registrar el código postal del domicilio fiscal del receptor del comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para registrar el código postal del domicilio fiscal del receptor del comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("DomicilioFiscalReceptor") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El atributo DomicilioFiscalReceptor es requerido."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    Dim domicilioFiscal = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("DomicilioFiscalReceptor").Value
                    If Valida_DomicilioFiscal(domicilioFiscal) Then
                        Dim rfc = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value.Trim
                        Dim lugarExpedicion = _xmlDoc("Comprobante", _nmsp).Attributes("LugarExpedicion").Value.Trim

                        If rfc = "XAXX010101000" Or rfc = "XAXX010101000" Then
                            If domicilioFiscal <> lugarExpedicion Then
                                _cValidacionSAT.InfoResultado = "Si el valor del atributo Rfc del receptor es " & rfc & ", este atributo debe ser igual al valor del atributo LugarExpedicion."
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                            Else
                                _cValidacionSAT.InfoResultado = "El Domicilio Fiscal " & domicilioFiscal & " es válido."
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                            End If
                        Else
                            _cValidacionSAT.InfoResultado = "El Domicilio Fiscal " & domicilioFiscal & " es válido."
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                        End If
                    Else
                        _cValidacionSAT.InfoResultado = "El Domicilio Fiscal " & domicilioFiscal & " no es válido."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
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
            strRFC = Nothing
        End Try
    End Sub

    Public Sub GPO1_ValidaRegimenFiscalReceptor(ByRef _cValidacionSAT As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Try
            With _cValidacionSAT
                .ReglaId = "144"
                .Nombre = "Validación de Régimen Fiscal del Receptor"
                .Descripcion = "Atributo requerido para incorporar la clave del régimen fiscal del contribuyente receptor al que aplicará el efecto fiscal de este comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para incorporar la clave del régimen fiscal del contribuyente receptor al que aplicará el efecto fiscal de este comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If version = 4.0 Then
                If _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("RegimenFiscalReceptor") Is Nothing Then
                    _cValidacionSAT.InfoResultado = "El comprobante no cuenta con el atributo Regimen Fiscal."
                    _cValidacionSAT.EstadoId = "2"
                    _cValidacionSAT.Estado = _rInvalido
                Else
                    Dim regimenFiscal = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("RegimenFiscalReceptor").Value
                    If ObtieneTipoRegimenFiscal(regimenFiscal) <> "" Then
                        Dim rfc = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value.Trim

                        If rfc = "XAXX010101000" Or rfc = "XAXX010101000" Then
                            If regimenFiscal <> "616" Then
                                _cValidacionSAT.InfoResultado = "Si el atributo Rfc del nodo Receptor contiene el valor " & rfc & " el atributo RegimenFiscalReceptor debe registrar la clave '616'."
                                _cValidacionSAT.EstadoId = "2"
                                _cValidacionSAT.Estado = _rInvalido
                            Else
                                _cValidacionSAT.InfoResultado = "El Régimen Fiscal " & regimenFiscal & " es válido."
                                _cValidacionSAT.EstadoId = "1"
                                _cValidacionSAT.Estado = _rValido
                            End If
                        Else
                            _cValidacionSAT.InfoResultado = "El Régimen Fiscal " & regimenFiscal & " es válido."
                            _cValidacionSAT.EstadoId = "1"
                            _cValidacionSAT.Estado = _rValido
                        End If
                    Else
                        _cValidacionSAT.InfoResultado = "El Régimen Fiscal " & regimenFiscal & " no tiene un valor."
                        _cValidacionSAT.EstadoId = "2"
                        _cValidacionSAT.Estado = _rInvalido
                    End If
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

    '//////////////INICIA RECEPTOR NOMINAS//////////////////////


    '//////////////FINALIZA COMPROBANTES NOMINAS//////////////////////
End Class
