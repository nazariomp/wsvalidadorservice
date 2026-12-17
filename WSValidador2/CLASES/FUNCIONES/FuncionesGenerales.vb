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
        ''ConexionString
        Public conString = "Password=SynecAdmin.,;Persist Security Info=True;User ID=endorsedbo;Initial Catalog=TimbreDigitalDB;Data Source=174.136.26.178"
        Public _strConnection As String = ConfigurationManager.ConnectionStrings("RECEPCION_ConnectionString").ConnectionString

        '   Variables Globales
        Public _FundamentoDefault As String = "ANEXO 20 de la Resolución Miscelánea Fiscal para 2014, publicada el 30 de diciembre de 2013."
        Public _rValido As String = "Válido"
        Public _rInvalido As String = "Inválido"
        Public _rAlerta As String = "Alerta"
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
            _Error = "<Resultado Error=""True"" MotivoError=""" & Descripcion & """ Estado=""Inválido"" EstadoId=""2"" NoValidaciones=""0"" NoValidos=""0"" NoInvalidos=""0"" NoAlertas=""0""></Resultado>"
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
            Dim Lic(1) As String

            Try
                '   0=Permitido
                '   1=No Permitido
                '   2=Expirado

                '   Listado de Licencias abiertas
                Lic(0) = "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7" 'Generica
                Lic(1) = "F0BFCFA6-237E-45C6-93AE-D6ACD0B0AF4C"
                'Lic(2) = "44EAD741-37FD-43C2-B708-5D0AE7700D0E" 'Infinitysoft pruebas
                'Lic(3) = "2624FBDE-E68F-4B98-BB27-67F902E6556B" 'Infinitysoft
                'Lic(4) = "AC778FCA-3C2A-4D57-AA3E-86E460E098E7" 'Altitux


                ns_fact = ObtieneNamespace(_version)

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

        Public Function ObtieneNamespace(ByVal _version As Decimal) As String
            Try
                If _version >= 2 AndAlso _version < 3 Then
                    Return nmsp2
                ElseIf _version >= 3 AndAlso _version < 4 Then
                    Return nmsp3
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

                Try
                    manager.AddNamespace("nmsFac", nmsp2)
                    _version = _xmlDoc.SelectSingleNode("nmsFac:Comprobante", manager).Attributes.GetNamedItem("version").Value
                Catch ex As Exception
                    _version = 0
                End Try

                If _version = 0 Then
                    Try
                        manager.RemoveNamespace("nmsFac", nmsp2)
                        manager.AddNamespace("nmsFac", nmsp3)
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

        Public Sub ContabilizaValidacionGrupo(ByVal _nodoPadre As XmlNode, ByVal _resultado As String)
            Select Case _resultado
                Case "1"
                    _nodoPadre.Attributes("NoValidos").Value += 1
                Case "2"
                    _nodoPadre.Attributes("NoInvalidos").Value += 1
                Case "3"
                    _nodoPadre.Attributes("NoAlertas").Value += 1
            End Select

            _nodoPadre.Attributes("NoValidaciones").Value += 1
        End Sub

        Public Function ValidaRFC(ByVal _rfc As String) As Boolean
            Dim bolRFCValido As Boolean = False
            Dim MatchObj As Match
            Dim rgEx As String = ""
            Try
                ' Exp regular RFC ^([A-ZÑ\x26]{3,4}([0-9]{2})(0[1-9]|1[0-2])(0[1-9]|1[0-9]|2[0-9]|3[0-1])[A-Z|\d]{3})$
                rgEx = "^([A-ZÑ\x26]{3,4}([0-9]{2})(0[1-9]|1[0-2])(0[1-9]|1[0-9]|2[0-9]|3[0-1])[A-Z|\d]{3})$"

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

        Public Function ObtieneCertificadosValidos(ByVal RFC As String) As String
            Dim dtCertificados As New DataTable
            Dim strCertificados As String = ""
            Dim strResult As String = ""

            Try
                dtCertificados = dtExecuteQuery("spGetCertificadosValidos_RFC", New Object() {RFC}, _strConnection)

                If dtCertificados.Rows.Count > 0 Then
                    For Each Row As DataRow In dtCertificados.Rows
                        strCertificados += String.Format("[{0}] ", Row.Item("no_serie"))
                    Next
                End If

                If strCertificados.Length > 0 Then
                    strResult = String.Format("{0}", strCertificados)
                End If

                Return strResult

            Catch ex As Exception
                Throw ex
            End Try
        End Function

        Public Function obtienePathFTPCertificadosSAT(ByVal _nombreArchivo As String) As String
            Dim _path As String = ""
            'ftp://ftp2.sat.gob.mx/Certificados/FEA/000010/000001/02/19/95/00001000000102199523.cer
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
                    Case 2
                        _XSLT_documento.Load(ConfigurationManager.AppSettings("cadenaoriginal_2_0"))
                    Case 2.2
                        _XSLT_documento.Load(ConfigurationManager.AppSettings("cadenaoriginal_2_2"))
                    Case 3
                        _XSLT_documento.Load(ConfigurationManager.AppSettings("cadenaoriginal_3_0"))
                    Case 3.2
                        _XSLT_documento.Load(ConfigurationManager.AppSettings("cadenaoriginal_3_2"))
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
                Dim md5 As MD5CryptoServiceProvider = New MD5CryptoServiceProvider()
                Dim dataMd5 As Byte() = md5.ComputeHash(cadena_byte)
                Dim resultMd5 As Boolean = rsa.VerifyHash(dataMd5, CryptoConfig.MapNameToOID("MD5"), sello_byte)
                Dim resultSha1 As Boolean = rsa.VerifyHash(dataSha1, CryptoConfig.MapNameToOID("SHA1"), sello_byte)
                Dim ret As String = "Sello inválido."
                If noCertificado = strNoCertificado Then
                    If resultMd5 Then
                        ret = "Sello con digestión MD5" '+ hash_md5(cadena)
                    Else
                        If (resultSha1) Then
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
            Dim intError As Int32 = 0

            Try
                For Each _grupo As XmlNode In _nodo.SelectNodes("Grupo")

                    intValidos += _grupo.Attributes("NoValidos").Value

                    intInvalidos += _grupo.Attributes("NoInvalidos").Value

                    intAlertas += _grupo.Attributes("NoAlertas").Value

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
                Else
                    _nodo.Attributes("EstadoId").Value = "1"
                    _nodo.Attributes("Estado").Value = _rValido
                End If

                _nodo.Attributes("NoValidos").Value = intValidos
                _nodo.Attributes("NoInvalidos").Value = intInvalidos
                _nodo.Attributes("NoAlertas").Value = intAlertas
                _nodo.Attributes("NoValidaciones").Value = intAlertas + intValidos + intInvalidos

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

        Public Function ObtieneTipoRegimenEmpleado(ByVal PITipoRegimenEmpleadoID As Int16) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetTipoRegimenEmpleado", New Object() {PITipoRegimenEmpleadoID}, _strConnection)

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

        Public Function ObtieneBanco(ByVal PIBancoID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetBanco", New Object() {PIBancoID}, _strConnection)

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

        Public Function ObtieneRiesgoPuesto(ByVal PIRiesgoPuestoID As Int16) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetRiesgoPuesto", New Object() {PIRiesgoPuestoID}, _strConnection)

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

        Public Function ObtieneTipoPercepcion(ByVal PITipoPercepcionID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetTipoPercepcion", New Object() {PITipoPercepcionID}, _strConnection)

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

        Public Function ObtieneTipoDeduccion(ByVal PITipoDeduccionID As String) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetTipoDeduccion", New Object() {PITipoDeduccionID}, _strConnection)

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

        Public Function ObtieneTipoIncapacidad(ByVal PITipoIncapacidadID As Int32) As String
            Dim dtTabla As New DataTable, _
                strResult As String = ""

            Try
                dtTabla = dtExecuteQuery("spGetTipoIncapacidad", New Object() {PITipoIncapacidadID}, _strConnection)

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

    End Module

End Namespace
