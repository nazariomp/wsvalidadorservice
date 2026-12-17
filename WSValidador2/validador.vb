Imports System.Xml

Module validador

    Public Function IdentificaTipoComprobante(ByVal _xmlDoc As XmlDocument, ByVal Version As Decimal, ByVal mapPath As String, ByVal flagValidaSello As Boolean, ByVal _mostrarSoloInvalidos As Boolean) As String
        Dim result As String = ""
        Try
            Select Case Version
                Case 2
                    Dim _validaCFD20 As New ValidaCFD20
                    result = _validaCFD20.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos)
                Case 2.2
                    Dim _validaCFD22 As New ValidaCFD22
                    result = _validaCFD22.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos)
                Case 3
                    Dim _validaCFDI30 As New ValidaCFDI30
                    result = _validaCFDI30.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos)
                Case 3.2
                    Dim _validaCFD32 As New ValidaCFDI32
                    result = _validaCFD32.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos)
                    'Case 4
                    '        '    result = ValidaCBB.ValidaAtributos(_xmlDoc)
                Case Else
                    result = CLASES.FUNCIONES.XMLError("Versión del comprobante no válida.")
            End Select
            If result.Substring(0, 1) <> "<" Then
                result = CLASES.FUNCIONES.XMLError(result)
            End If
        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: IdentificaTipoComprobante", ex)
            result = CLASES.FUNCIONES.XMLError("Ocurrió una excepción al validar el comprobante. #002")
        End Try
        Return result
    End Function

End Module
