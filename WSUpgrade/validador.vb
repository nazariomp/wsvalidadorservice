Imports System.Xml

Module validador

    Public Function IdentificaTipoComprobante(ByVal _xmlDoc As XmlDocument, ByVal Version As Decimal, ByVal mapPath As String, ByVal flagValidaSello As Boolean, ByVal _mostrarSoloInvalidos As Boolean, ByVal tipoComprobante As String) As String
        Dim result As String = ""

        Try
            Select Case Version
                Case 3.2
                    Dim _validaCFD32 As New ValidaCFDI32
                    result = _validaCFD32.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                Case 3.3
                    If tipoComprobante = "P" Then
                        Dim _validaCFDIPagos As New ValidaCFDIPagos
                        result = _validaCFDIPagos.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                    ElseIf tipoComprobante = "I" Then
                        Dim _validaCFDI33 As New ValidaCFDI33
                        result = _validaCFDI33.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                    ElseIf tipoComprobante = "E" Then
                        Dim _validaCFDI33 As New ValidaCFDI33
                        result = _validaCFDI33.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                    ElseIf tipoComprobante = "N" Then
                        Dim _validaCFDINominas As New ValidaCFDINomina33
                        result = _validaCFDINominas.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                    Else
                        result = "Tipo de comprobante no válido."
                    End If
                Case 4.0
                    If tipoComprobante = "P" Then
                        Dim _validaCFDIPagos As New ValidaCFDIPagos40
                        result = _validaCFDIPagos.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                    ElseIf tipoComprobante = "I" Then
                        Dim _validaCFDI40 As New ValidaCFDI40
                        result = _validaCFDI40.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                    ElseIf tipoComprobante = "E" Then
                        Dim _validaCFDI40 As New ValidaCFDI40
                        result = _validaCFDI40.ValidaComprobante(_xmlDoc, mapPath, _mostrarSoloInvalidos, flagValidaSello, tipoComprobante, Version)
                    Else
                        result = "Tipo de comprobante no válido."
                    End If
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
