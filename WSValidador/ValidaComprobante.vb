Imports System.Xml
Imports System.Xml.Schema
Imports System.Data.SqlClient
Imports System.IO
Imports System
Imports System.Configuration
Imports WSValidador.CLASSES.FUNCIONES.FuncionesGenerales
Module ValidaComprobante

    Public Function IdentificaTipoComprobante(ByVal _xmlDoc As XmlDocument, ByVal Version As Decimal, ByVal mapPath As String, ByVal flagValidaSello As Boolean) As String
        Dim result As String = ""
        Try
            Select Case Version
                Case 2
                    Dim _validaCFD20 As New ValidaCFD20
                    result = _validaCFD20.ValidaAtributos(_xmlDoc, mapPath)
                Case 2.2
                    Dim _validaCFD22 As New ValidaCFD22
                    result = _validaCFD22.ValidaAtributos(_xmlDoc, mapPath)
                Case 3
                    Dim _validaCFD30 As New ValidaCFDI30
                    result = _validaCFD30.ValidaAtributos(_xmlDoc, mapPath, flagValidaSello)
                Case 3.2
                    Dim _validaCFD32 As New ValidaCFDI32
                    result = _validaCFD32.ValidaAtributos(_xmlDoc, mapPath, flagValidaSello)
                    'Case 4
                    '    result = ValidaCBB.ValidaAtributos(_xmlDoc)
                Case Else
                    result = CLASSES.FUNCIONES.XMLError("Versión del comprobante no válida.")
            End Select
            If result.Substring(0, 1) <> "<" Then
                result = CLASSES.FUNCIONES.XMLError(result)
            End If
        Catch ex As Exception
            Ticket.SendTicket("Excepción en el WS de validacion: IdentificaTipoComprobante", ex)
            result = CLASSES.FUNCIONES.XMLError("Internal Error #002.")
        End Try
        Return result
    End Function

End Module
