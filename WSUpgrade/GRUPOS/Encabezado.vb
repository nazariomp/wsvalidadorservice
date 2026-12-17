Imports System.Xml
Imports WSUpgrade.CLASES.FUNCIONES

Module Encabezado

    Public Sub GeneraEncabezado(ByRef _cEncabezado As EncabezadoClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim nmsp_timbre As String = "http://www.sat.gob.mx/TimbreFiscalDigital"
        Dim version As Decimal = 0.0
        Try
            version = GetVersion(_xmlDoc)

            ''CFDI 4.0
            If version = 4.0 Then
                Try
                    _cEncabezado.Emisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                Catch ex As Exception
                    _cEncabezado.Emisor = ""
                End Try

                Try
                    _cEncabezado.RazonEmisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Nombre").Value
                Catch ex As Exception
                    _cEncabezado.RazonEmisor = ""
                End Try

                Try
                    _cEncabezado.Receptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value
                Catch ex As Exception
                    _cEncabezado.Receptor = ""
                End Try

                Try
                    _cEncabezado.RazonReceptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Nombre").Value
                Catch ex As Exception
                    _cEncabezado.RazonReceptor = ""
                End Try

                Try
                    _cEncabezado.FechaComprobante = _xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value
                Catch ex As Exception
                    _cEncabezado.FechaComprobante = ""
                End Try

                Try
                    _cEncabezado.Version = _xmlDoc("Comprobante", _nmsp).Attributes("Version").Value
                Catch ex As Exception
                    _cEncabezado.Version = ""
                End Try

                Try
                    _cEncabezado.Serie = _xmlDoc("Comprobante", _nmsp).Attributes("Serie").Value
                Catch ex As Exception
                    _cEncabezado.Serie = ""
                End Try

                Try
                    _cEncabezado.Folio = _xmlDoc("Comprobante", _nmsp).Attributes("Folio").Value
                Catch ex As Exception
                    _cEncabezado.Folio = ""
                End Try

                Try
                    _cEncabezado.Importe = _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value
                Catch ex As Exception
                    _cEncabezado.Importe = ""
                End Try

                Try
                    _cEncabezado.UUID = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("UUID").Value
                Catch ex As Exception
                    _cEncabezado.UUID = ""
                End Try

                ''CFDI 3.3
            ElseIf version = 3.3 Then
                Try
                    _cEncabezado.Emisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Rfc").Value
                Catch ex As Exception
                    _cEncabezado.Emisor = ""
                End Try

                Try
                    _cEncabezado.RazonEmisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("Nombre").Value
                Catch ex As Exception
                    _cEncabezado.RazonEmisor = ""
                End Try

                Try
                    _cEncabezado.Receptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Rfc").Value
                Catch ex As Exception
                    _cEncabezado.Receptor = ""
                End Try

                Try
                    _cEncabezado.RazonReceptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("Nombre").Value
                Catch ex As Exception
                    _cEncabezado.RazonReceptor = ""
                End Try

                Try
                    _cEncabezado.FechaComprobante = _xmlDoc("Comprobante", _nmsp).Attributes("Fecha").Value
                Catch ex As Exception
                    _cEncabezado.FechaComprobante = ""
                End Try

                Try
                    _cEncabezado.Version = _xmlDoc("Comprobante", _nmsp).Attributes("Version").Value
                Catch ex As Exception
                    _cEncabezado.Version = ""
                End Try

                Try
                    _cEncabezado.Serie = _xmlDoc("Comprobante", _nmsp).Attributes("Serie").Value
                Catch ex As Exception
                    _cEncabezado.Serie = ""
                End Try

                Try
                    _cEncabezado.Folio = _xmlDoc("Comprobante", _nmsp).Attributes("Folio").Value
                Catch ex As Exception
                    _cEncabezado.Folio = ""
                End Try

                Try
                    _cEncabezado.Importe = _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value
                Catch ex As Exception
                    _cEncabezado.Importe = ""
                End Try

                Try
                    _cEncabezado.UUID = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", nmsp_timbre).Attributes("UUID").Value
                Catch ex As Exception
                    _cEncabezado.UUID = ""
                End Try

                ''CFDI 3.2
            Else

                Try
                    _cEncabezado.Emisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("rfc").Value
                Catch ex As Exception
                    _cEncabezado.Emisor = ""
                End Try

                Try
                    _cEncabezado.RazonEmisor = _xmlDoc("Comprobante", _nmsp).Item("Emisor", _nmsp).Attributes("nombre").Value
                Catch ex As Exception
                    _cEncabezado.RazonEmisor = ""
                End Try

                Try
                    _cEncabezado.Receptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("rfc").Value
                Catch ex As Exception
                    _cEncabezado.Receptor = ""
                End Try

                Try
                    _cEncabezado.RazonReceptor = _xmlDoc("Comprobante", _nmsp).Item("Receptor", _nmsp).Attributes("nombre").Value
                Catch ex As Exception
                    _cEncabezado.RazonReceptor = ""
                End Try

                Try
                    _cEncabezado.FechaComprobante = _xmlDoc("Comprobante", _nmsp).Attributes("fecha").Value
                Catch ex As Exception
                    _cEncabezado.FechaComprobante = ""
                End Try

                Try
                    _cEncabezado.Version = _xmlDoc("Comprobante", _nmsp).Attributes("version").Value
                Catch ex As Exception
                    _cEncabezado.Version = ""
                End Try

                Try
                    _cEncabezado.Serie = _xmlDoc("Comprobante", _nmsp).Attributes("serie").Value
                Catch ex As Exception
                    _cEncabezado.Serie = ""
                End Try

                Try
                    _cEncabezado.Folio = _xmlDoc("Comprobante", _nmsp).Attributes("folio").Value
                Catch ex As Exception
                    _cEncabezado.Folio = ""
                End Try

                Try
                    _cEncabezado.Importe = _xmlDoc("Comprobante", _nmsp).Attributes("total").Value
                Catch ex As Exception
                    _cEncabezado.Importe = ""
                End Try

                Try
                    _cEncabezado.UUID = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("TimbreFiscalDigital", _nmsp).Attributes("UUID").Value
                Catch ex As Exception
                    _cEncabezado.UUID = ""
                End Try
            End If

        Catch ex As Exception
            '   Se ignora
        End Try
    End Sub

End Module
