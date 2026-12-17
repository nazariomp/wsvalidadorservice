Imports System.Xml.Xsl
Imports System.Xml.XPath
Imports System.IO
Imports System.Threading
Imports System.Xml

Namespace SELLO.SAT

    Public Class SelloSAT

        Private _EncodingMode = "base64"
        Private _Charset = "utf-8"

        Public Function GeneraSelloDigital(ByVal cadenaOriginal As String, ByVal KeyFile As String, ByVal Password As String) As String
            Dim pkey As Chilkat.PrivateKey = New Chilkat.PrivateKey

            Try
                'pkey.LoadPkcs8EncryptedFile("C:\SAT\aaa010101aaa_csd_01.key", "a0123456789")
                pkey.LoadPkcs8EncryptedFile(KeyFile, Password)
                Dim success As Boolean
                Dim pkeyXml As String

                pkeyXml = pkey.GetXml
                Dim rsa As Chilkat.Rsa = New Chilkat.Rsa

                success = rsa.UnlockComponent("PYLCOMRSA_8vGd4zQh1DvZ")

                If (success <> True) Then
                    Throw (New Exception("RSA component unlock failed"))
                End If

                success = rsa.ImportPrivateKey(pkeyXml)
                If (success <> True) Then
                    Throw (New Exception(rsa.LastErrorText))
                End If

                rsa.EncodingMode = _EncodingMode
                rsa.Charset = _Charset
                rsa.LittleEndian = 0


                Dim base64Sig As String
                'If Today.Date >= CDate("2011-01-01") Then
                '    base64Sig = rsa.SignStringENC(cadenaOriginal, "sha-1")
                'Else
                '    base64Sig = rsa.SignStringENC(cadenaOriginal, "md5")
                'End If

                If Today.Date >= CDate("2017-07-01") Then
                    base64Sig = rsa.SignStringENC(cadenaOriginal, "sha-256")
                Else
                    base64Sig = rsa.SignStringENC(cadenaOriginal, "sha-1")
                End If

                Return base64Sig
            Catch ex As Exception
                Throw (ex)
            End Try
        End Function

        Public Function GeneraCertificado(ByVal KeyFile As String) As String
            Dim CkCert As New Chilkat.Cert

            Try
                CkCert.LoadFromFile(KeyFile)
                Return CkCert.GetEncoded()
                'Return FormatearSerieCert(CkCert.GetEncoded())
            Catch ex As Exception
                Throw (ex)
            End Try
        End Function

        Public Function ObtieneNoCertificado(ByVal KeyFile As String) As String
            Dim CkCert As New Chilkat.Cert

            Try
                CkCert.LoadFromFile(KeyFile)
                Return FormatearSerieCert(CkCert.SerialNumber)
                '
            Catch ex As Exception
                Throw (ex)
            End Try
        End Function

        Public Function ObtieneFechaExpiracionCertificado(ByVal KeyFile As String) As DateTime
            Dim CkCert As New Chilkat.Cert

            Try
                CkCert.LoadFromFile(KeyFile)
                Return CkCert.ValidTo
                '
            Catch ex As Exception
                Throw (ex)
            End Try
        End Function

        Public Function ObtieneCertificadoVigente(ByVal KeyFile As String) As Boolean
            Dim CkCert As New Chilkat.Cert

            Try
                CkCert.LoadFromFile(KeyFile)
                Return CkCert.Expired
                '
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
        'Desdocumentada 15/09/2015
        Public Shared Function GeneraCadenaOriginal(ByVal xmlString As String) As String
            Dim cadenaOriginal As String = ""

            '---------------------------------------------------------------------------
            Dim transform As New Xsl.XslCompiledTransform
            Dim document As New XmlDocument
            Dim navigator As XPath.XPathNavigator
            Dim output As New StringWriter
            document.LoadXml(xmlString)
            navigator = document.CreateNavigator()
            transform.Load(System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly.Location()) & "\FILES\cadenaoriginal_2_0.xslt")
            transform.Transform(navigator, Nothing, output)
            GeneraCadenaOriginal = output.ToString

        End Function

        Public Shared Function GeneraCadenaOriginalv22(ByVal xmlString As String) As String
            Dim cadenaOriginal As String = ""
            Dim transform As New Xsl.XslCompiledTransform
            Dim document As New XmlDocument
            Dim navigator As XPath.XPathNavigator
            Dim output As New StringWriter
            document.LoadXml(xmlString)
            navigator = document.CreateNavigator()
            transform.Load(System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly.Location()) & "\FILES\cadenaoriginal_2_2.xslt")
            transform.Transform(navigator, Nothing, output)
            GeneraCadenaOriginalv22 = output.ToString
        End Function

        'desdocumentada 15/09/2015
        Public Shared Function GeneraCadenaOriginalv3(ByVal xmlString As String) As String
            Try
                Dim cadenaOriginal As String = ""
                Dim transform As New Xsl.XslCompiledTransform
                Dim document As New XmlDocument
                Dim navigator As XPath.XPathNavigator
                Dim output As New StringWriter
                document.LoadXml(xmlString)
                navigator = document.CreateNavigator()
                transform.Load(System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly.Location()) & "\FILES\cadenaoriginal_3_0.xslt")
                transform.Transform(navigator, Nothing, output)
                GeneraCadenaOriginalv3 = output.ToString
            Catch ex As Exception
                Throw (ex)
            End Try

        End Function

        Public Shared Function GeneraCadenaOriginalv32(ByVal xmlString As String) As String
            Try
                Dim cadenaOriginal As String = ""
                Dim transform As New Xsl.XslCompiledTransform
                Dim document As New XmlDocument
                Dim navigator As XPath.XPathNavigator
                Dim output As New StringWriter
                document.LoadXml(xmlString)
                navigator = document.CreateNavigator()
                transform.Load(System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly.Location()) & "\FILES\cadenaoriginal_3_2.xslt")
                transform.Transform(navigator, Nothing, output)
                GeneraCadenaOriginalv32 = output.ToString
            Catch ex As Exception
                Throw (ex)
            End Try

        End Function

        Public Shared Function GeneraCadenaOriginalTFD(ByVal xmlString As String) As String
            Try
                Dim cadenaOriginal As String = ""
                Dim transform As New Xsl.XslCompiledTransform
                Dim document As New XmlDocument
                Dim navigator As XPath.XPathNavigator
                Dim output As New StringWriter
                document.LoadXml(xmlString)
                navigator = document.CreateNavigator()
                transform.Load(System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly.Location()) & "\FILES\cadenaoriginal_TFD_1_0.xslt")
                transform.Transform(navigator, Nothing, output)
                GeneraCadenaOriginalTFD = output.ToString
            Catch ex As Exception
                Throw (ex)
            End Try
        End Function

#Region "CFDI 3.3"

        Public Shared Function GeneraCadenaOriginalv33(ByVal xmlString As String) As String
            Try
                Dim cadenaOriginal As String = ""
                Dim transform As New Xsl.XslCompiledTransform
                Dim document As New XmlDocument
                Dim navigator As XPath.XPathNavigator
                Dim output As New StringWriter
                document.LoadXml(xmlString)
                navigator = document.CreateNavigator()
                transform.Load(System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly.Location()) & "\FILES\cadenaoriginal_3_3.xslt")
                transform.Transform(navigator, Nothing, output)
                GeneraCadenaOriginalv33 = output.ToString
            Catch ex As Exception
                Throw (ex)
            End Try

        End Function

        Public Shared Function GeneraCadenaOriginalTFD11(ByVal xmlString As String) As String
            Try
                Dim cadenaOriginal As String = ""
                Dim transform As New Xsl.XslCompiledTransform
                Dim document As New XmlDocument
                Dim navigator As XPath.XPathNavigator
                Dim output As New StringWriter
                document.LoadXml(xmlString)
                navigator = document.CreateNavigator()
                transform.Load(System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly.Location()) & "\FILES\cadenaoriginal_TFD_1_1.xslt")
                transform.Transform(navigator, Nothing, output)
                GeneraCadenaOriginalTFD11 = output.ToString
            Catch ex As Exception
                Throw (ex)
            End Try
        End Function
#End Region

    End Class

End Namespace
