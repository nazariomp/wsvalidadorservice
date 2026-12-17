Imports System.Xml
Imports System.Data.SqlClient
Imports System.Net
Imports System.IO
Imports System.Xml.XPath
Imports System.Security.Cryptography.X509Certificates
Imports System.Security.Cryptography

Namespace CLASES.FUNCIONES

    Module FuncionesGenerales

        Dim isGuid As Regex = New Regex("^(\{){0,1}[0-9a-fA-F]{8}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{12}(\}){0,1}$", RegexOptions.Compiled)
        Public nmsp2 As String = "http://www.sat.gob.mx/cfd/2"
        Public nmsp3 As String = "http://www.sat.gob.mx/cfd/3"
        Public nmsp4 As String = "http://www.sat.gob.mx/cfd/4"
        Public pago10 As String = "http://www.sat.gob.mx/Pagos"
        Public pago20 As String = "http://www.sat.gob.mx/Pagos20"

        ''ConexionString
        Public conString As String = ConfigurationManager.ConnectionStrings("Timbrado_ConnectionString").ConnectionString '"Password=SynecAdmin.,;Persist Security Info=True;User ID=endorsedbo;Initial Catalog=TimbreDigitalDB;Data Source=174.136.26.178"
        'Public conString = "Password=SynecAdmin.,;Persist Security Info=True;User ID=endorsedbo;Initial Catalog=TimbreDigitalDB;Data Source=198.252.75.113"
        Public _strConnection As String = ConfigurationManager.ConnectionStrings("RECEPCION_ConnectionString").ConnectionString
        Public _urlBase As String = ConfigurationManager.AppSettings("UrlBase").ToString()
        '   Variables Globales
        Public _FundamentoDefault As String = "ANEXO 20 de la Resolución Miscelánea Fiscal para 2017, publicada el 23 de diciembre de 2016"
        Public _rValido As String = "Válido"
        Public _rInvalido As String = "Inválido"
        Public _rAlerta As String = "Alerta"
        Public _rRegistroSAT As String = "RegistroSAT"
        Public _strErrorDefault = "La validación no pudo ser concretada debido a una excepción o intermitencia en el servicio, puede intentar nuevamente o si lo desea puede asesorarse con proveedor."

        Public Function dtExecuteQuery(ByVal sqlQuery As String, ByVal arrayParameters() As Object, ByVal connectionString As String) As DataTable
            Dim dataAdapterEQ As New SqlDataAdapter
            Dim dataSetEQ As New DataSet
            Dim commBuilderEQ As New SqlCommandBuilder
            Dim connectionEQ As New SqlConnection(connectionString)
            Dim commandEQ As New SqlCommand(sqlQuery, connectionEQ)
            Dim int_ParametersCount As Integer
            Dim str_ParamaterName As String
            Dim obj_ValueParameter As Object

            Try
                connectionEQ.Open()
                commandEQ.CommandType = CommandType.StoredProcedure
                commandEQ.CommandTimeout = 0
                SqlCommandBuilder.DeriveParameters(commandEQ)
                With commandEQ.Parameters
                    For int_ParametersCount = 1 To commandEQ.Parameters.Count - 1
                        obj_ValueParameter = arrayParameters(int_ParametersCount - 1)
                        str_ParamaterName = commandEQ.Parameters(int_ParametersCount).ParameterName
                        If obj_ValueParameter.ToString() = "NULL" Then obj_ValueParameter = System.DBNull.Value
                        .Item(str_ParamaterName).Value = obj_ValueParameter
                    Next
                End With
                dataAdapterEQ.SelectCommand = commandEQ
                dataAdapterEQ.Fill(dataSetEQ, "dtEQ")
                dtExecuteQuery = dataSetEQ.Tables(0)
            Catch ex As Exception
                'SendError
                Return Nothing
            Finally
                If IsNothing(commandEQ) = False Then
                    commandEQ.Dispose()
                End If
                If IsNothing(connectionEQ) = False Then
                    connectionEQ.Close()
                    connectionEQ.Dispose()
                End If

            End Try
        End Function

        Public Function XMLError(ByVal Descripcion As String) As String
            Dim _Error As String = ""
            _Error = "<Resultado Error=""True"" MotivoError=""" & Descripcion & """ Estado=""Inválido"" EstadoId=""2"" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0"" NoRegistroSAT=""0""></Resultado>"
            Return _Error
        End Function

        Public Function XMLErrorConsulta(ByVal Descripcion As String) As String
            Dim _Error As String = ""
            _Error = "<Consulta Error=""True""" & Descripcion & """ ></Consulta>"
            Return _Error
        End Function

        Public Function EsGuid(ByVal candidate As String) As Boolean
            Dim isValid As Boolean = False
            If (Not (candidate) Is Nothing) Then
                If isGuid.IsMatch(candidate) Then
                    isValid = True
                End If
            End If
            Return isValid
        End Function

        Public Function ValidaLicencia(ByVal _xmlDoc As XmlDocument, ByVal _version As Decimal, ByVal _accountCode As String, ByRef _rfcEmisor As String, ByRef _rfcReceptor As String, ByRef _fechaFactura As String) As Boolean
            Dim _permitir As Boolean = False
            Dim ns_fact As String = ""
            Dim RFCEmisor As String = ""
            Dim RFCReceptor As String = ""
            Dim Lic(0) As String

            Try
                '   0=Permitido
                '   1=No Permitido
                '   2=Expirado

                '   Listado de Licencias abiertas
                'Lic(0) = "D23B4016-3C41-41DB-93EA-5A92A3B5EDB8" 'Generica
                Lic(0) = "F0BFCFA6-237E-45C6-93AE-D6ACD0B0AF4C"
                'Lic(0) = "8618D3DB-5565-4FF0-BA1E-44AD25F9F5AD" 'FRISA
                'Lic(2) = "44EAD741-37FD-43C2-B708-5D0AE7700D0E" 'Infinitysoft pruebas
                'Lic(3) = "2624FBDE-E68F-4B98-BB27-67F902E6556B" 'Infinitysoft
                'Lic(4) = "AC778FCA-3C2A-4D57-AA3E-86E460E098E7" 'Altitux


                ns_fact = ObtieneNamespace(_version)

                If _version = 4.0 Then
                    Try
                        RFCEmisor = Replace(Replace(_xmlDoc("Comprobante", ns_fact).Item("Emisor", ns_fact).Attributes("Rfc").Value, " ", ""), "-", "")
                        _rfcEmisor = RFCEmisor
                    Catch ex As Exception
                        RFCEmisor = ""
                        _rfcEmisor = ""
                    End Try

                    Try
                        RFCReceptor = Replace(Replace(_xmlDoc("Comprobante", ns_fact).Item("Receptor", ns_fact).Attributes("Rfc").Value, " ", ""), "-", "")
                        _rfcReceptor = RFCReceptor
                    Catch ex As Exception
                        RFCReceptor = ""
                        _rfcReceptor = ""
                    End Try

                    Try
                        _fechaFactura = _xmlDoc("Comprobante", ns_fact).Attributes("Fecha").Value
                    Catch ex As Exception
                        _fechaFactura = "1900-01-01"
                    End Try


                    '' CFDI 3.3
                ElseIf _version = 3.3 Then
                    Try
                        RFCEmisor = Replace(Replace(_xmlDoc("Comprobante", ns_fact).Item("Emisor", ns_fact).Attributes("Rfc").Value, " ", ""), "-", "")
                        _rfcEmisor = RFCEmisor
                    Catch ex As Exception
                        RFCEmisor = ""
                        _rfcEmisor = ""
                    End Try

                    Try
                        RFCReceptor = Replace(Replace(_xmlDoc("Comprobante", ns_fact).Item("Receptor", ns_fact).Attributes("Rfc").Value, " ", ""), "-", "")
                        _rfcReceptor = RFCReceptor
                    Catch ex As Exception
                        RFCReceptor = ""
                        _rfcReceptor = ""
                    End Try

                    Try
                        _fechaFactura = _xmlDoc("Comprobante", ns_fact).Attributes("Fecha").Value
                    Catch ex As Exception
                        _fechaFactura = "1900-01-01"
                    End Try

                Else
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

                End If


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

        Public Function ObtieneNamespace(ByVal _version As Decimal) As String
            Try
                If _version >= 2 AndAlso _version < 3 Then
                    Return nmsp2
                ElseIf _version >= 3 AndAlso _version < 4 Then
                    Return nmsp3
                ElseIf _version >= 4 AndAlso _version < 5 Then
                    Return nmsp4
                Else
                    Return ""
                End If
            Catch ex As Exception
                Return ""
            End Try
        End Function

        Private Function ObtienePermiso(ByVal _rfc As String, ByVal _accountCode As String) As Boolean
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

        Public Function GetVersion(ByVal _xmlDoc As XmlDocument) As Decimal
            Dim _version As Decimal = 0
            Dim manager As XmlNamespaceManager

            Try
                manager = New XmlNamespaceManager(_xmlDoc.NameTable)

                If _version = 0 Then
                    Try
                        manager.AddNamespace("nmsFac", nmsp3)
                        _version = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("version").Value
                    Catch ex As Exception
                        _version = 0
                    End Try
                End If

                ''Version 3.3
                If _version = 0 Then
                    Try
                        manager.AddNamespace("nmsFac", nmsp3)
                        _version = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("Version").Value
                    Catch ex As Exception
                        _version = 0
                    End Try
                End If

                ''Version 4.0
                If _version = 0 Then
                    Try
                        manager.AddNamespace("nmsFac", nmsp4)
                        _version = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("Version").Value
                    Catch ex As Exception
                        _version = 0
                    End Try
                End If

                Return _version
            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function GetTipoComprobante(ByVal _xmlDoc As XmlDocument, _version As String) As String
            Dim _tipoComprobante As String = ""
            Dim manager As XmlNamespaceManager

            Try
                manager = New XmlNamespaceManager(_xmlDoc.NameTable)

                If _version = 3.2 Then
                    manager.AddNamespace("nmsFac", nmsp3)
                    _tipoComprobante = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("tipoDeComprobante").Value
                ElseIf _version = 3.3 Then
                    manager.AddNamespace("nmsFac", nmsp3)
                    _tipoComprobante = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("TipoDeComprobante").Value
                ElseIf _version = 4.0 Then
                    manager.AddNamespace("nmsFac", nmsp4)
                    _tipoComprobante = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("TipoDeComprobante").Value
                End If
                'If _tipoComprobante = "" Then
                'Try
                '    manager.AddNamespace("nmsFac", nmsp3)
                '    _tipoComprobante = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("TipoDeComprobante").Value
                'Catch ex As Exception
                '    _tipoComprobante = ""
                'End Try
                'End If

                Return _tipoComprobante
            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Sub ContabilizaValidacionGrupo(ByVal _nodoPadre As XmlNode, ByVal _resultado As String)
            Select Case _resultado
                Case "1"
                    _nodoPadre.Attributes("NoValidos").Value += 1
                Case "2"
                    _nodoPadre.Attributes("NoInvalidos").Value += 1
                Case "3"
                    _nodoPadre.Attributes("NoAlertas").Value += 1
                Case "4"
                    _nodoPadre.Attributes("NoRegistroSAT").Value += 1
            End Select

            _nodoPadre.Attributes("NoValidaciones").Value += 1
        End Sub

        Public Function ValidaRFC(ByVal _rfc As String) As Boolean
            Dim bolRFCValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                ' Exp regular RFC ^([A-ZÑ\x26]{3,4}([0-9]{2})(0[1-9]|1[0-2])(0[1-9]|1[0-9]|2[0-9]|3[0-1])[A-Z|\d]{3})$
                'rgEx = "^([A-ZÑ\x26]{3,4}([0-9]{2})(0[1-9]|1[0-2])(0[1-9]|1[0-9]|2[0-9]|3[0-1])[A-Z|\d]{3})$"
                rgEx = "[A-Z&amp;Ñ]{3,4}[0-9]{2}(0[1-9]|1[012])(0[1-9]|[12][0-9]|3[01])[A-Z0-9]{2}[0-9A]"

                MatchObj = Regex.Match(_rfc, rgEx)

                If MatchObj.Success Then
                    bolRFCValido = True
                Else
                    bolRFCValido = False
                End If

                Return bolRFCValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaCP(ByVal _cp As Integer) As Boolean
            Dim bolCPValido As Boolean = False
            Dim matchObj As Match
            Dim rgEx As String = ""

            Try
                rgEx = "[0-9]{5}"
                matchObj = Regex.Match(Convert.ToString(_cp), rgEx)
                If matchObj.Success Then
                    bolCPValido = True
                Else
                    bolCPValido = False
                End If

                Return bolCPValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Sub AgregaValidacionAPadre(ByRef _mostrarSoloInvalidos As Boolean, ByRef cValidacion As ValidacionClass, ByRef xmlResultado As XmlDocument, ByRef nodoValidacion As XmlDocumentFragment, ByRef _nodo As XmlNode)
            If Not (_mostrarSoloInvalidos AndAlso cValidacion.EstadoId = "1") Then
                nodoValidacion = xmlResultado.CreateDocumentFragment
                nodoValidacion.InnerXml = cValidacion.ToXML
                _nodo.ChildNodes(0).AppendChild(nodoValidacion)
            End If
            If cValidacion.ErrorDesc = "True" Then
                _nodo.ChildNodes(0).Attributes("Error").Value = "True"
            End If
        End Sub

        'Public Function ObtieneCertificadosValidos(ByVal RFC As String) As String
        '    Dim dtCertificados As New DataTable
        '    Dim strCertificados As String = ""
        '    Dim strResult As String = ""

        '    Try
        '        dtCertificados = dtExecuteQuery("spGetCertificadosValidos_RFC", New Object() {RFC}, _strConnection)

        '        If dtCertificados.Rows.Count > 0 Then
        '            For Each Row As DataRow In dtCertificados.Rows
        '                strCertificados += String.Format("[{0}] ", Row.Item("no_serie"))
        '            Next
        '        End If

        '        If strCertificados.Length > 0 Then
        '            strResult = String.Format("{0}", strCertificados)
        '        End If

        '        Return strResult

        '    Catch ex As Exception
        '        Throw ex
        '    End Try
        'End Function

        Public Function ObtieneMetodosDePago() As String
            Dim dtTipoMetodoDePago As New DataTable
            Dim strMetodoDePago As String = ""
            Dim strResult As String = ""

            Try
                dtTipoMetodoDePago = dtExecuteQuery("spGetTipoMetodoPago", New Object() {}, _strConnection)

                If dtTipoMetodoDePago.Rows.Count > 0 Then
                    For Each Row As DataRow In dtTipoMetodoDePago.Rows
                        strMetodoDePago += String.Format("[{0} - {1}] ", Row.Item("TipoMetodoPagoID"), Row.Item("TipoMetodoPago"))
                    Next
                End If

                If strMetodoDePago.Length > 0 Then
                    strResult = String.Format("{0}", strMetodoDePago)
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function obtienePathFTPCertificadosSAT(ByVal _nombreArchivo As String) As String
            Dim _path As String = ""
            'ftp://ftp2.sat.gob.mx/Certificados/FEA/000010/000001/02/19/95/00001000000102199523.cer
            'nueva forma
            'https://rdc.sat.gob.mx/rccf/000010/000003/05/06/15/25/00001000000305061525.cer
            Try
                _path = _nombreArchivo.Substring(0, 6) & "/"
                _path &= _nombreArchivo.Substring(6, 6) & "/"
                _path &= _nombreArchivo.Substring(12, 2) & "/"
                _path &= _nombreArchivo.Substring(14, 2) & "/"
                _path &= _nombreArchivo.Substring(16, 2) & "/"

                Return _path
            Catch ex As Exception
                Return ""
            End Try
        End Function

        Public Sub Download(ByVal ftpPath As String, ByVal filePath As String)
            Try
                My.Computer.Network.DownloadFile(ftpPath, filePath)
            Catch ex As Exception
                Throw New Exception(ex.Message.ToString())
            End Try
            'Dim reqFTP As FtpWebRequest = Nothing
            'Dim ftpStream As Stream = Nothing
            'Try
            '    Dim outputStream As New FileStream(filePath, FileMode.Create)
            '    reqFTP = DirectCast(FtpWebRequest.Create(New Uri(ftpPath)), FtpWebRequest)
            '    reqFTP.Method = WebRequestMethods.Ftp.DownloadFile
            '    reqFTP.UseBinary = True
            '    reqFTP.Credentials = New NetworkCredential("", "")
            '    Dim response As FtpWebResponse = DirectCast(reqFTP.GetResponse(), FtpWebResponse)
            '    ftpStream = response.GetResponseStream()
            '    Dim cl As Long = response.ContentLength
            '    Dim bufferSize As Integer = 2048
            '    Dim readCount As Integer
            '    Dim buffer As Byte() = New Byte(bufferSize - 1) {}

            '    readCount = ftpStream.Read(buffer, 0, bufferSize)
            '    While readCount > 0
            '        outputStream.Write(buffer, 0, readCount)
            '        readCount = ftpStream.Read(buffer, 0, bufferSize)
            '    End While

            '    ftpStream.Close()
            '    outputStream.Close()
            '    response.Close()
            'Catch ex As Exception
            '    If ftpStream IsNot Nothing Then
            '        ftpStream.Close()
            '        ftpStream.Dispose()
            '    End If
            '    Throw New Exception(ex.Message.ToString())
            'End Try
        End Sub

        Public Sub VerirficaFileSize(ByVal _archivo As String)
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

        Public Function formatearCertificado(ByVal cert As String)
            Dim nCert As String
            nCert = Strings.Replace(cert, vbCrLf, Nothing)
            Return nCert
        End Function

        Public Function GeneraCadenaOriginal(ByVal xmlString As String, ByVal version As Decimal) As String
            Try
                Dim cadenaOriginal As String = ""
                Dim _XSLT_documento As New Xsl.XslCompiledTransform
                Select Case version
                    'Case 3.2
                    '    _XSLT_documento.Load(_urlBase & ConfigurationManager.AppSettings("cadenaoriginal_3_2"))
                    Case 3.3
                        _XSLT_documento.Load(_urlBase & ConfigurationManager.AppSettings("cadenaoriginal_3_3"))
                    Case 4.0
                        _XSLT_documento.Load(_urlBase & ConfigurationManager.AppSettings("cadenaoriginal_4_0"))
                End Select

                Dim doc As XPathDocument = New XPathDocument(New StringReader(xmlString))

                Dim sw As StringWriter = New StringWriter
                _XSLT_documento.Transform(doc, Nothing, sw)
                cadenaOriginal = sw.ToString
                sw.Close()
                _XSLT_documento = Nothing
                Return cadenaOriginal

            Catch ex As Exception
                Throw (ex)
            End Try
        End Function

        Public Function ValidaSelloDigital(ByVal selloDigital As String, ByVal cert As String, ByVal cadena As String, ByVal noCertificado As String) As String

            Try
                Dim sello_byte As Byte() = Convert.FromBase64String(selloDigital)
                Dim cert_byte As Byte() = Convert.FromBase64String(cert)
                Dim certificado As X509Certificate2 = New X509Certificate2(cert_byte)
                Dim strNoCertificado As String = FormatearSerieCert(certificado.SerialNumber)
                Dim spk As String = certificado.PublicKey.Key.ToXmlString(False)
                Dim pk As AsymmetricAlgorithm = AsymmetricAlgorithm.Create()
                pk.FromXmlString(spk)

                Dim rsa As RSACryptoServiceProvider = DirectCast(pk, RSACryptoServiceProvider)

                rsa.PersistKeyInCsp = True

                Dim cadena_byte As Byte() = System.Text.Encoding.UTF8.GetBytes(cadena)

                Dim sha1 As SHA1CryptoServiceProvider = New SHA1CryptoServiceProvider()
                Dim dataSha1 As Byte() = sha1.ComputeHash(cadena_byte)

                Dim sha256 As SHA256Managed = New SHA256Managed()
                Dim dataSha256 As Byte() = sha256.ComputeHash(cadena_byte)

                Dim md5 As MD5CryptoServiceProvider = New MD5CryptoServiceProvider()
                Dim dataMd5 As Byte() = md5.ComputeHash(cadena_byte)

                Dim resultMd5 As Boolean = rsa.VerifyHash(dataMd5, CryptoConfig.MapNameToOID("MD5"), sello_byte)
                Dim resultSha1 As Boolean = rsa.VerifyHash(dataSha1, CryptoConfig.MapNameToOID("SHA1"), sello_byte)
                Dim resultSha256 As Boolean = rsa.VerifyHash(dataSha256, CryptoConfig.MapNameToOID("SHA256"), sello_byte)
                Dim ret As String = "Sello inválido."
                If noCertificado = strNoCertificado Then
                    If resultMd5 Then
                        ret = "Sello con digestión MD5" '+ hash_md5(cadena)
                    ElseIf resultSha256 Then
                        If resultSha256 Then
                            ret = "Sello con digestión SHA256" '+ hash_sha1(cadena)
                        Else
                            ret = "La digestión del sello no es la requerida por el SAT, verifique que el contenido de su comprobante no haya sido modificado. ( verificar caracteres especiales y acentos )"
                        End If
                    Else
                        If resultSha1 Then
                            ret = "Sello con digestión SHA1" '+ hash_sha1(cadena)
                        Else
                            ret = "La digestión del sello no es la requerida por el SAT, verifique que el contenido de su comprobante no haya sido modificado. ( verificar caracteres especiales y acentos )"
                        End If
                    End If
                Else
                    ret = "El número de serie en el atributo noCertificado " & noCertificado & " no corresponde al del certificado"
                End If

                Return ret

            Catch ex As Exception
                'Throw (ex)
                Throw New Exception("Truena Sello")
            End Try
        End Function

        Private Function FormatearSerieCert(ByVal Serie As String) As String
            Dim Certificado As String = ""
            Dim noSeparador As Integer

            For noSeparador = 2 To Len(Serie) Step 2
                Certificado = Certificado & Mid(Serie, noSeparador, 1)
            Next
            FormatearSerieCert = Certificado
        End Function

        Public Sub AsignaEstadoDeGrupo(ByRef _nodo As XmlNode)
            Try
                If _nodo.SelectNodes("Validacion[@EstadoId='2']").Count > 0 Then
                    _nodo.Attributes("Estado").Value = "Inválido"
                    _nodo.Attributes("EstadoId").Value = "2"
                ElseIf _nodo.SelectNodes("Validacion[@EstadoId='3']").Count > 0 Then
                    _nodo.Attributes("Estado").Value = "Alerta"
                    _nodo.Attributes("EstadoId").Value = "3"
                ElseIf _nodo.SelectNodes("Validacion[@EstadoId='4']").Count > 0 Then
                    _nodo.Attributes("Estado").Value = "RegistroSAT"
                    _nodo.Attributes("EstadoId").Value = "4"
                Else
                    _nodo.Attributes("Estado").Value = "Válido"
                    _nodo.Attributes("EstadoId").Value = "1"
                End If
            Catch ex As Exception

            End Try
        End Sub

        Public Function XMLDocumentTrim(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String) As XmlDocument
            TrimNodos(_xmlDoc("Comprobante", _nmsp))
            Return _xmlDoc
        End Function

        Private Sub TrimNodos(ByRef _elemento As XmlElement)
            Try
                For Each elem As XmlElement In _elemento.ChildNodes
                    TrimNodos(elem)
                Next

                For Each atributo As XmlAttribute In _elemento.Attributes
                    atributo.Value = Trim(atributo.Value)
                Next
            Catch ex As Exception

            End Try
        End Sub

        Public Sub CalculaResultadoValidacion(ByRef _nodo As XmlNode)
            Dim intValidos As Int32 = 0
            Dim intInvalidos As Int32 = 0
            Dim intAlertas As Int32 = 0
            Dim intRegistroSAT As Int32 = 0
            Dim intError As Int32 = 0

            Try
                For Each _grupo As XmlNode In _nodo.SelectNodes("Grupo")

                    intValidos += _grupo.Attributes("NoValidos").Value

                    intInvalidos += _grupo.Attributes("NoInvalidos").Value

                    intAlertas += _grupo.Attributes("NoAlertas").Value

                    intRegistroSAT += _grupo.Attributes("NoRegistroSAT").Value

                    If _grupo.Attributes("Error").Value = "True" Then
                        intError += 1
                    End If
                Next

                If intInvalidos > 0 Then
                    _nodo.Attributes("EstadoId").Value = "2"
                    _nodo.Attributes("Estado").Value = _rInvalido
                ElseIf intAlertas > 0 Then
                    _nodo.Attributes("EstadoId").Value = "3"
                    _nodo.Attributes("Estado").Value = _rAlerta
                ElseIf intRegistroSAT > 0 Then
                    _nodo.Attributes("EstadoId").Value = "4"
                    _nodo.Attributes("Estado").Value = _rRegistroSAT
                Else
                    _nodo.Attributes("EstadoId").Value = "1"
                    _nodo.Attributes("Estado").Value = _rValido
                End If

                _nodo.Attributes("NoValidos").Value = intValidos
                _nodo.Attributes("NoInvalidos").Value = intInvalidos
                _nodo.Attributes("NoAlertas").Value = intAlertas
                _nodo.Attributes("NoRegistroSAT").Value = intRegistroSAT
                _nodo.Attributes("NoValidaciones").Value = intAlertas + intValidos + intInvalidos + intRegistroSAT

                If intError > 0 Then
                    _nodo.Attributes("Error").Value = "True"
                End If

            Catch ex As Exception
                'Se Ignora
            End Try
        End Sub

        Public Function ReplaceChars(ByVal _cadena As String) As String
            _cadena = Replace(_cadena, "<", "&lt;")
            _cadena = Replace(_cadena, ">", "&gt;")
            _cadena = Replace(_cadena, """", "&quot;")
            _cadena = Replace(_cadena, "'", "&apos;")
            _cadena = Replace(_cadena, "&", "&amp;")
            Return _cadena
        End Function

        Public Function ReplaceCharsReverse(ByVal _cadena As String) As String
            _cadena = Replace(_cadena, "&lt;", "<")
            _cadena = Replace(_cadena, "&gt;", ">")
            _cadena = Replace(_cadena, "&quot;", """")
            _cadena = Replace(_cadena, "&apos;", "'")
            _cadena = Replace(_cadena, "&amp;", "&")
            Return _cadena
        End Function

        Public Function ObtieneTipoRegimen(ByVal TipoRegimenID As Int16) As Boolean
            Dim dtTabla As New DataTable

            Try
                dtTabla = dtExecuteQuery("spGetTipoRegimen", New Object() {TipoRegimenID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtieneBanco(ByVal PIBancoID As String) As Boolean
            Dim dtTabla As New DataTable

            Try
                dtTabla = dtExecuteQuery("spGetBanco", New Object() {PIBancoID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneRiesgoPuesto(ByVal RiesgoPuestoID As Int16) As Boolean
            Dim dtTabla As New DataTable
            Try
                dtTabla = dtExecuteQuery("spGetRiesgoPuesto", New Object() {RiesgoPuestoID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtieneTipoPercepcion(ByVal TipoPercepcionID As String) As Boolean
            Dim dtTabla As New DataTable

            Try
                dtTabla = dtExecuteQuery("spGetTipoPercepcion", New Object() {TipoPercepcionID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneTipoDeduccion(ByVal TipoDeduccionID As String) As Boolean
            Dim dtTabla As New DataTable
            Try
                dtTabla = dtExecuteQuery("spGetTipoDeduccion", New Object() {TipoDeduccionID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneTipoIncapacidad(ByVal TipoIncapacidadID As String) As Boolean
            Dim dtTabla As New DataTable

            Try
                dtTabla = dtExecuteQuery("spGetTipoIncapacidad", New Object() {TipoIncapacidadID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Throw ex
            End Try
        End Function

#Region "CFDI 3.3"

        Public Function ObtieneTipoRegimenFiscal(ByVal PITipoRegimenID As Int16) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetRegimenFiscal", New Object() {PITipoRegimenID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneClaveProducto(ByVal PIClaveProdServID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetClaveProdServ", New Object() {PIClaveProdServID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneUnidad(ByVal PIClaveUnidadID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetUnidad", New Object() {PIClaveUnidadID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneCodigoPostal(ByVal PICodigoPostalID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetCodigoPostal", New Object() {PICodigoPostalID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneFormaPago(ByVal PIFormaPagoID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetFormaPago", New Object() {PIFormaPagoID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneImpuesto(ByVal PIImpuestoID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetImpuesto", New Object() {PIImpuestoID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneMetodoPago(ByVal PIMetodoPagoID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetMetodoPago", New Object() {PIMetodoPagoID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneMoneda(ByVal PIMonedaID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetMoneda", New Object() {PIMonedaID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtienePais(ByVal PIPaisID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetPais", New Object() {PIPaisID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneTipoRelacionCFDI(ByVal PITipoRelacionID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetTipoRelacionCFDI", New Object() {PITipoRelacionID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function ObtieneUsoCFDI(ByVal PIUsoCFDID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetUsoCFDI", New Object() {PIUsoCFDID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    strResult = dtTabla.Rows(0).Item(0).ToString
                Else
                    strResult = ""
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function
#End Region

        Public Function ValidaIdDocumento(ByVal idDocumento As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[a-f0-9A-F]{8}-[a-f0-9A-F]{4}-[a-f0-9A-F]{4}-[a-f0-9A-F]{4}-[a-f0-9A-F]{12}"

                MatchObj = Regex.Match(idDocumento, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaFecha_aaaammdd(ByVal _fecha_aaaammdd As String) As Boolean
            Dim bolRFCValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "([12]\d{3}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01]))"

                MatchObj = Regex.Match(_fecha_aaaammdd, rgEx)

                If MatchObj.Success Then
                    bolRFCValido = True
                Else
                    bolRFCValido = False
                End If

                Return bolRFCValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaNumDiasPagados(ByVal numDiasPagados As String) As Boolean
            Dim bolRFCValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "(([1-9][0-9]{0,4})|[0])(.[0-9]{3})?"

                MatchObj = Regex.Match(numDiasPagados, rgEx)

                If MatchObj.Success Then
                    bolRFCValido = True
                Else
                    bolRFCValido = False
                End If

                Return bolRFCValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaSerie(ByVal serie As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{1,25}"

                MatchObj = Regex.Match(serie, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaFolio(ByVal folio As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{1,40}"

                MatchObj = Regex.Match(folio, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaConfirmacion(ByVal confirmacion As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[0-9a-zA-Z]{5}"

                MatchObj = Regex.Match(confirmacion, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaTimbreFiscalDigital(ByVal _uuid As String, ByVal _rfcEmisor As String, ByVal _rfcReceptor As String, ByVal _total As String) As Boolean
            Dim esValido As Boolean = False
            Dim oConsulta As New ConsultaCFDIService.ConsultaCFDIService
            Dim oAcuse As New ConsultaCFDIService.Acuse()

            Try
                oAcuse = oConsulta.Consulta("?re=" & _rfcEmisor & "&rr=" & _rfcReceptor & "&tt=" & _total & "&id=" & _uuid)
                If oAcuse.Estado = "Cancelado" Then
                    esValido = True
                ElseIf oAcuse.Estado = "Vigente" Then
                    esValido = False
                End If

            Catch ex As Exception
                Return True
            End Try
        End Function

        Public Function ValidaRazonSocial(ByVal nombre As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{1,254}"

                MatchObj = Regex.Match(nombre, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaRegistroPatronal(ByVal registroPatronal As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{1,20}"

                MatchObj = Regex.Match(registroPatronal, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaNumSeguridadSocial(ByVal numSeguridadSocial As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[0-9]{1,15}"

                MatchObj = Regex.Match(numSeguridadSocial, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaAntiguedad(ByVal antiguedad As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "P(([1-9][0-9]{0,3})|0)W|P([1-9][0-9]?Y)?(([19]|1[012])M)?(0|[1-9]|[12][0-9]|3[01])D"

                MatchObj = Regex.Match(antiguedad, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtieneTipoContrato(ByVal TipoContratoID As String) As Boolean
            Dim dtTabla As New DataTable, _
                strResult As Boolean = False

            Try
                dtTabla = dtExecuteQuery("spGetTipoContrato", New Object() {TipoContratoID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtieneTipoJornada(ByVal TipoJornadaID As String) As Boolean
            Dim dtTabla As New DataTable, _
                strResult As Boolean = False

            Try
                dtTabla = dtExecuteQuery("spGetTipoContrato", New Object() {TipoJornadaID}, _strConnection)

                If dtTabla.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaNumEmpleado(ByVal numEmpleado As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{1,15}"

                MatchObj = Regex.Match(numEmpleado, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaDepartamento(ByVal departamento As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{1,100}"

                MatchObj = Regex.Match(departamento, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ValidaPuesto(ByVal puesto As String) As Boolean
            Dim esValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{1,100}"

                MatchObj = Regex.Match(puesto, rgEx)

                If MatchObj.Success Then
                    esValido = True
                Else
                    esValido = False
                End If

                Return esValido
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtienePeriocidadPago(ByVal PeriocidadPagoID As String) As Boolean
            Dim dtTable As New DataTable

            Try
                dtTable = dtExecuteQuery("spGetPeriocidadPago", New Object() {PeriocidadPagoID}, _strConnection)

                If dtTable.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtieneEstado(ByVal EstadoID As String) As Boolean
            Dim dtTable As New DataTable

            Try
                dtTable = dtExecuteQuery("spGetEstado", New Object() {EstadoID}, _strConnection)

                If dtTable.Rows.Count > 0 Then
                    Return True
                Else
                    Return False
                End If

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function Valida_Clave(ByVal clave As String) As Boolean
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[^|]{3,15}"

                MatchObj = Regex.Match(clave, rgEx)

                If MatchObj.Success Then
                    Return True
                Else
                    Return False
                End If
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtieneTipoPercepcionPorConcepto(ByVal TipoPercepcionID As String) As String
            Dim dtTable As New DataTable
            Dim _concepto As String = ""

            Try
                dtTable = dtExecuteQuery("spGetTipoPercepcionPorConcepto", New Object() {TipoPercepcionID}, _strConnection)

                If dtTable.Rows.Count > 0 Then
                    _concepto = dtTable.Rows(0).Item(0).ToString
                Else
                    _concepto = ""
                End If

                Return _concepto

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function ObtieneTipoDeduccionPorConcepto(ByVal TipoDeduccionID As String) As String
            Dim dtTable As New DataTable
            Dim _concepto As String = ""

            Try
                dtTable = dtExecuteQuery("spGetTipoDeduccionPorConcepto", New Object() {TipoDeduccionID}, _strConnection)

                If dtTable.Rows.Count > 0 Then
                    _concepto = dtTable.Rows(0).Item(0).ToString
                Else
                    _concepto = ""
                End If

                Return _concepto

            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function GetInformacionGlobalPeriodicidad(ByVal periodicidad As String) As Boolean
            Dim resultado As Boolean
            Dim listPeriodicidades As List(Of String) = New List(Of String)()
            listPeriodicidades.Add("01")
            listPeriodicidades.Add("02")
            listPeriodicidades.Add("03")
            listPeriodicidades.Add("04")
            listPeriodicidades.Add("05")

            resultado = listPeriodicidades.Exists(Function(x) x = periodicidad)

            Return resultado
        End Function

        Public Function GetInformacionGlobalMeses(ByVal mes As String) As Boolean
            Dim resultado As Boolean
            Dim listMeses As List(Of String) = New List(Of String)()
            listMeses.Add("01")
            listMeses.Add("02")
            listMeses.Add("03")
            listMeses.Add("04")
            listMeses.Add("05")
            listMeses.Add("06")
            listMeses.Add("07")
            listMeses.Add("08")
            listMeses.Add("09")
            listMeses.Add("10")
            listMeses.Add("11")
            listMeses.Add("12")
            listMeses.Add("13")
            listMeses.Add("14")
            listMeses.Add("15")
            listMeses.Add("16")
            listMeses.Add("17")
            listMeses.Add("18")

            resultado = listMeses.Exists(Function(x) x = mes)

            Return resultado
        End Function

        Public Function Valida_DomicilioFiscal(ByVal cp As String) As Boolean
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                rgEx = "[0-9]{5}"

                MatchObj = Regex.Match(cp, rgEx)

                If MatchObj.Success Then
                    Return True
                Else
                    Return False
                End If
            Catch ex As Exception
                Return False
            End Try
        End Function

        Public Function GetConceptoObjetoImp(ByVal clave As String) As Boolean
            Dim resultado As Boolean
            Dim listObjetoImp As List(Of String) = New List(Of String)()
            listObjetoImp.Add("01")
            listObjetoImp.Add("02")
            listObjetoImp.Add("03")
            listObjetoImp.Add("04")

            resultado = listObjetoImp.Exists(Function(x) x = clave)

            Return resultado
        End Function

        Public Function GetExportacion(ByVal clave As String) As Boolean
            Dim resultado As Boolean
            Dim listExportacion As List(Of String) = New List(Of String)()
            listExportacion.Add("01")
            listExportacion.Add("02")
            listExportacion.Add("03")

            resultado = listExportacion.Exists(Function(x) x = clave)

            Return resultado
        End Function

    End Module

End Namespace
