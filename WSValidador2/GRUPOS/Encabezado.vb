Imports System.Xml
Imports WSValidador2.CLASES.FUNCIONES

Module Encabezado

    Public Sub GeneraEncabezado(ByRef _cEncabezado As EncabezadoClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Try
            Try
                _cEncabezado.Emisor = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc").Value)
            Catch ex As Exception
                _cEncabezado.Emisor = ""
            End Try

            Try
                _cEncabezado.RazonEmisor = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("nombre").Value)
            Catch ex As Exception
                _cEncabezado.RazonEmisor = ""
            End Try

            Try
                _cEncabezado.Receptor = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("rfc").Value)
            Catch ex As Exception
                _cEncabezado.Receptor = ""
            End Try

            Try
                _cEncabezado.RazonReceptor = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("nombre").Value)
            Catch ex As Exception
                _cEncabezado.RazonReceptor = ""
            End Try

            Try
                _cEncabezado.FechaComprobante = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value)
            Catch ex As Exception
                _cEncabezado.FechaComprobante = ""
            End Try

            Try
                _cEncabezado.Version = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Attributes("version").Value)
            Catch ex As Exception
                _cEncabezado.Version = ""
            End Try

            Try
                _cEncabezado.Serie = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Attributes("serie").Value)
            Catch ex As Exception
                _cEncabezado.Serie = ""
            End Try

            Try
                _cEncabezado.Folio = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Attributes("folio").Value)
            Catch ex As Exception
                _cEncabezado.Folio = ""
            End Try

            Try
                _cEncabezado.Importe = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Attributes("total").Value)
            Catch ex As Exception
                _cEncabezado.Importe = ""
            End Try

            Try
                _cEncabezado.UUID = ReplaceChars(_xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", _nmsp).Attributes("UUID").Value)
            Catch ex As Exception
                _cEncabezado.UUID = ""
            End Try

        Catch ex As Exception
            '   Se ignora
        End Try
    End Sub

End Module
