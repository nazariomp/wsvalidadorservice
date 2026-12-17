Imports System.Configuration
Imports System.Xml
Imports System.Xml.XPath
Imports System.IO
Imports System.Security.Cryptography.X509Certificates
Imports System.Security.Cryptography
Imports System.Data.SqlClient
Imports System.Net

Namespace CLASSES.FUNCIONES
    Module FuncionesGenerales

        Public conString = "Password=SynecAdmin.,;Persist Security Info=True;User ID=endorsedbo;Initial Catalog=TimbreDigitalDB;Data Source=174.136.26.178"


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

        Public Function GeneraCadenaOriginalTimbrado(ByVal xmlString As String) As String
            Try
                Dim cadenaOriginal As String = ""
                Dim _XSLT_documento As New Xsl.XslCompiledTransform

                _XSLT_documento.Load(ConfigurationManager.AppSettings("cadenaoriginal_TFD_1_0"))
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
                Throw (ex)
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

        Public Function formatearCertificado(ByVal cert As String)
            Dim nCert As String
            nCert = Strings.Replace(cert, vbCrLf, Nothing)
            Return nCert
        End Function

        Public Function obtienePathFTPCertificados(ByVal _nombreArchivo As String) As String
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

        Public Function XMLDocumentTrim(ByVal _xmlDoc As XmlDocument, ByVal version As Decimal) As XmlDocument
            If version = 2 OrElse version = 2.2 Then
                TrimNodos(_xmlDoc("Comprobante"))
            Else
                TrimNodos(_xmlDoc("Comprobante", "http://www.sat.gob.mx/cfd/3"))
            End If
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

    End Module
End Namespace
