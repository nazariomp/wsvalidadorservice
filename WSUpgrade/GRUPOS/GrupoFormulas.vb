Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales
Imports System.Xml
Imports System.Windows.Forms
Class GrupoFormulas

    Private _nmsp_locales As String = "http://www.sat.gob.mx/implocal"
    Private _nmsp_Nomina As String = "http://www.sat.gob.mx/nomina"
    Private _nmsp_Nomina12 As String = "http://www.sat.gob.mx/nomina12"

    Public Sub GeneraGrupoFormulas(ByRef _cGrupoFormulas As GrupoClass)
        Try
            With _cGrupoFormulas
                .GrupoId = "4"
                .Nombre = "GRUPO DE VALIDACION DE FORMULAS Y ARITMETICA"
                .Descripcion = "Contiene las validaciones que se realizan sobre los importes y cantidades del comprobante."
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

    Public Sub GPO4_ValidaSubtotal(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim decSubtotal As Decimal = 0.0
        Dim _subTotal As Decimal = 0.0
        Dim decIEPS As Decimal = 0.0
        Dim decSubtotalAlterno As Decimal = 0.0
        Dim decSubtotalRound As Decimal = 0.0

        Try
            With _cValidacionFormula
                .ReglaId = "401"
                .Nombre = "Validación de Subtotal"
                .Descripcion = "Valida que el valor de subtotal coincida con la suma de los importes del comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para representar la suma de los importes antes de descuentos e impuestos."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper
                Case "P"
                    If _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value = 0 Then
                        _cValidacionFormula.InfoResultado = "El atributo Subtotal es válido. Se debe regitrar el valor de cero 0."
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.EstadoId = "1"
                    ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value <> 0 Then
                        _cValidacionFormula.InfoResultado = "El atributo Subtotal debe regitrar el valor de cero 0."
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.EstadoId = "2"
                    End If
                Case "I", "E"
                    If version = 4.0 Then
                        For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).ChildNodes
                            If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                                decSubtotal += _nodo.Attributes("Importe").Value
                            End If
                        Next

                        '   IEPS DE COMBUSTIBLES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.Element AndAlso _traslado.Attributes("Impuesto").Value = "003" Then
                                    decIEPS = _traslado.Attributes("Importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decIEPS = 0.0
                        End Try

                        Try
                            _subTotal = _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value
                        Catch ex As Exception
                            _subTotal = 0.0
                        End Try


                        '' CFDI 3.3
                    ElseIf version = 3.3 Then
                        For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).ChildNodes
                            If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                                decSubtotal += _nodo.Attributes("Importe").Value
                            End If
                        Next

                        '   IEPS DE COMBUSTIBLES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.Element AndAlso _traslado.Attributes("Impuesto").Value = "003" Then
                                    decIEPS = _traslado.Attributes("Importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decIEPS = 0.0
                        End Try

                        Try
                            _subTotal = _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value
                        Catch ex As Exception
                            _subTotal = 0.0
                        End Try

                        '' CFDI 3.2
                    Else
                        For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).ChildNodes
                            If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                                decSubtotal += _nodo.Attributes("importe").Value
                                'decSubtotalNomina = _nodo.Attributes("importe").Value
                            End If
                        Next

                        '   IEPS DE COMBUSTIBLES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.Element AndAlso _traslado.Attributes("impuesto").Value = "IEPS" Then
                                    decIEPS = _traslado.Attributes("importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decIEPS = 0.0
                        End Try

                        Try
                            _subTotal = _xmlDoc("Comprobante", _nmsp).Attributes("subTotal").Value
                        Catch ex As Exception
                            _subTotal = 0.0
                        End Try

                    End If

                    ''TODOS LOS COMPROBANTES EXCEPTO NOMINA
                    decSubtotalAlterno = Math.Round(decSubtotal, 4, MidpointRounding.AwayFromZero) + Math.Round(decIEPS, 4, MidpointRounding.AwayFromZero)
                    decSubtotalRound = Math.Round(decSubtotal, 2, MidpointRounding.AwayFromZero)

                    If decSubtotalRound = _subTotal Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El cálculo del subtotal es válido."
                    ElseIf decSubtotalAlterno = _subTotal Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El cálculo del subtotal es válido."
                    ElseIf (_subTotal - decSubtotal) > -1 AndAlso (_subTotal - decSubtotal) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del subtotal es válido, aunque contiene redondeo."
                    ElseIf (_subTotal - decSubtotalAlterno) > -1 AndAlso (_subTotal - decSubtotalAlterno) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del subtotal es válido, aunque contiene redondeo."
                    Else
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del subtotal no coincide con la sumatoria de importes, esto puede deberse a que se esta aplicando un impuesto IEPS como el caso de Combustibles."
                    End If

                Case "N"

                    Dim _sumaPersepciones As Decimal = 0
                    Dim _sumaDeduccionesODescuentos As Decimal = 0
                    Dim _sumaOtrosPagos As Decimal = 0
                    Dim _sumaExento As Decimal = 0
                    Dim _sumaGravado As Decimal = 0
                    Dim _sumaTotal As Decimal = 0
                    Dim _total As Decimal = 0
                    Dim _subTotall As Decimal = 0
                    Dim _descuento As Decimal = 0
                    Dim total As Decimal = 0

                    For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Percepciones", _nmsp_Nomina).ChildNodes
                        If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                            _sumaExento += _nodo.Attributes("ImporteExento").Value
                            _sumaGravado += _nodo.Attributes("ImporteGravado").Value
                        End If
                    Next

                    Try
                        _sumaPersepciones = _sumaExento + _sumaGravado
                    Catch ex As Exception
                    End Try

                    For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Deducciones", _nmsp_Nomina).ChildNodes
                        If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                            _sumaDeduccionesODescuentos += _nodo.Attributes("Importe").Value
                        End If
                    Next

                    For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("OtrosPagos", _nmsp_Nomina).ChildNodes
                        If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                            _sumaOtrosPagos += _nodo.Attributes("Importe").Value
                        End If
                    Next

                    Try
                        _sumaTotal = _sumaPersepciones + _sumaOtrosPagos - _sumaDeduccionesODescuentos
                    Catch ex As Exception
                    End Try

                    Try
                        _subTotall = _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value
                    Catch ex As Exception
                    End Try

                    Try
                        _descuento = _xmlDoc("Comprobante", _nmsp).Attributes("Descuento").Value
                    Catch ex As Exception
                    End Try

                    Try
                        total = _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value
                    Catch ex As Exception

                    End Try

                    Try
                        _total = _subTotal - _descuento
                    Catch ex As Exception
                    End Try

                    If Math.Round(_sumaTotal, 2, MidpointRounding.AwayFromZero) = _total AndAlso total = Math.Round(_sumaTotal, 2, MidpointRounding.AwayFromZero) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El cálculo del Total es válido."
                    ElseIf (_total - _sumaTotal) > -1 AndAlso (_total - _sumaTotal) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del Total es válido, aunque contiene redondeo."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El cálculo del Total no coincide."
                    End If

                    _sumaPersepciones = Nothing
                    _sumaDeduccionesODescuentos = Nothing
                    _sumaOtrosPagos = Nothing
                    _sumaExento = Nothing
                    _sumaGravado = Nothing
                    _sumaTotal = Nothing
                    _total = Nothing
                    _subTotall = Nothing
                    _descuento = Nothing
                    total = Nothing

            End Select

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            decSubtotal = Nothing
            _subTotal = Nothing
            decIEPS = Nothing
            decSubtotalAlterno = Nothing
            decSubtotalRound = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaTotal(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim decTotal As Decimal = 0.0
        Dim decSubtotal As Decimal = 0.0
        Dim decDescuentos As Decimal = 0.0
        Dim decTraslados As Decimal = 0.0
        Dim decRetenciones As Decimal = 0.0
        Dim _total As Decimal = 0.0
        Dim decTotalGasolinero As Decimal = 0.0
        Dim decIEPS As Decimal = 0.0

        Try
            With _cValidacionFormula
                .ReglaId = "402"
                .Nombre = "Validación de Total"
                .Descripcion = "Valida que el valor de total coincida con la aplicación de la fórmula establecida en el Anexo 20."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para representar la suma del subtotal, menos los descuentos aplicables, más los impuestos trasladados, menos los impuestos retenidos."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            ''Se busca si existe el Nodo de Nomina
            'Try
            '    If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina) Is Nothing Then
            '        blnNomina = True
            '    Else
            '        blnNomina = False
            '    End If
            'Catch ex As Exception
            '    blnNomina = False
            'End Try

            '_version = GetVersion(_xmlDoc)

            Select Case tipoComprobante
                Case "P"
                    If _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value = 0 Then
                        _cValidacionFormula.InfoResultado = "El atributo Total es válido."
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.EstadoId = "1"
                    ElseIf _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value <> 0 Then
                        _cValidacionFormula.InfoResultado = "El atributo Total debe regitrar el valor de cero 0."
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.EstadoId = "2"
                    End If
                Case "I", "E"
                    '' CFDI 4.0
                    If version = 4.0 Then
                        Try
                            _total = _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value
                        Catch ex As Exception
                            _total = 0.0
                        End Try

                        Try
                            decSubtotal = _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value
                        Catch ex As Exception
                            decSubtotal = 0.0
                        End Try

                        Try
                            decDescuentos = _xmlDoc("Comprobante", _nmsp).Attributes("Descuento").Value
                        Catch ex As Exception
                            decDescuentos = 0.0
                        End Try

                        '   TRASLADOS
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                                    Try
                                        decTraslados += _traslado.Attributes("Importe").Value
                                    Catch ex As Exception
                                        decTraslados = decTraslados
                                    End Try
                                End If
                            Next
                        Catch ex As Exception
                            decTraslados = 0.0
                        End Try
                        '   TRASLADOS LOCALES
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                                    For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                                        If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "TrasladosLocales" Then
                                            decTraslados += eleImpLocal.Attributes("Importe").Value
                                        End If
                                    Next
                                End If
                            End If
                        Catch ex As Exception
                            decTraslados = 0.0
                        End Try
                        '   RETENCIONES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Retenciones", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                                    Try
                                        decRetenciones += _traslado.Attributes("Importe").Value
                                    Catch ex As Exception
                                        decRetenciones = decRetenciones
                                    End Try
                                End If
                            Next
                        Catch ex As Exception
                            decRetenciones = 0.0
                        End Try
                        '   RETENCIONES LOCALES
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                                    For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                                        If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "RetencionesLocales" Then
                                            decRetenciones += eleImpLocal.Attributes("Importe").Value
                                        End If
                                    Next
                                End If
                            End If
                        Catch ex As Exception
                            decRetenciones = 0.0
                        End Try

                        '   IEPS DE COMBUSTIBLES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.Element AndAlso _traslado.Attributes("Impuesto").Value = "003" Then
                                    decIEPS = _traslado.Attributes("Importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decIEPS = 0.0
                        End Try

                        '' CFDI 3.3
                    ElseIf version = 3.3 Then
                        Try
                            _total = _xmlDoc("Comprobante", _nmsp).Attributes("Total").Value
                        Catch ex As Exception
                            _total = 0.0
                        End Try

                        Try
                            decSubtotal = _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value
                        Catch ex As Exception
                            decSubtotal = 0.0
                        End Try

                        Try
                            decDescuentos = _xmlDoc("Comprobante", _nmsp).Attributes("Descuento").Value
                        Catch ex As Exception
                            decDescuentos = 0.0
                        End Try

                        '   TRASLADOS
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                                    Try
                                        decTraslados += _traslado.Attributes("Importe").Value
                                    Catch ex As Exception
                                        decTraslados = decTraslados
                                    End Try
                                End If
                            Next
                        Catch ex As Exception
                            decTraslados = 0.0
                        End Try
                        '   TRASLADOS LOCALES
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                                    For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                                        If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "TrasladosLocales" Then
                                            decTraslados += eleImpLocal.Attributes("Importe").Value
                                        End If
                                    Next
                                End If
                            End If
                        Catch ex As Exception
                            decTraslados = 0.0
                        End Try
                        '   RETENCIONES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Retenciones", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                                    Try
                                        decRetenciones += _traslado.Attributes("Importe").Value
                                    Catch ex As Exception
                                        decRetenciones = decRetenciones
                                    End Try
                                End If
                            Next
                        Catch ex As Exception
                            decRetenciones = 0.0
                        End Try
                        '   RETENCIONES LOCALES
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                                    For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                                        If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "RetencionesLocales" Then
                                            decRetenciones += eleImpLocal.Attributes("Importe").Value
                                        End If
                                    Next
                                End If
                            End If
                        Catch ex As Exception
                            decRetenciones = 0.0
                        End Try

                        '   IEPS DE COMBUSTIBLES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.Element AndAlso _traslado.Attributes("Impuesto").Value = "003" Then
                                    decIEPS = _traslado.Attributes("Importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decIEPS = 0.0
                        End Try

                        ''CFDI 3.2
                    Else
                        Try
                            _total = _xmlDoc("Comprobante", _nmsp).Attributes("total").Value
                        Catch ex As Exception
                            _total = 0.0
                        End Try

                        Try
                            decSubtotal = _xmlDoc("Comprobante", _nmsp).Attributes("subTotal").Value
                        Catch ex As Exception
                            decSubtotal = 0.0
                        End Try

                        Try
                            decDescuentos = _xmlDoc("Comprobante", _nmsp).Attributes("descuento").Value
                        Catch ex As Exception
                            decDescuentos = 0.0
                        End Try

                        '   TRASLADOS
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                                    decTraslados += _traslado.Attributes("importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decTraslados = 0.0
                        End Try
                        '   TRASLADOS LOCALES
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                                    For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                                        If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "TrasladosLocales" Then
                                            decTraslados += eleImpLocal.Attributes("Importe").Value
                                        End If
                                    Next
                                End If
                            End If
                        Catch ex As Exception
                            decTraslados = 0.0
                        End Try
                        '   RETENCIONES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Retenciones", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                                    decRetenciones += _traslado.Attributes("importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decRetenciones = 0.0
                        End Try
                        '   RETENCIONES LOCALES
                        Try
                            If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                                    For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                                        If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "RetencionesLocales" Then
                                            decRetenciones += eleImpLocal.Attributes("Importe").Value
                                        End If
                                    Next
                                End If
                            End If
                        Catch ex As Exception
                            decRetenciones = 0.0
                        End Try

                        '   IEPS DE COMBUSTIBLES
                        Try
                            For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                                If _traslado.NodeType = XmlNodeType.Element AndAlso _traslado.Attributes("impuesto").Value = "IEPS" Then
                                    decIEPS = _traslado.Attributes("importe").Value
                                End If
                            Next
                        Catch ex As Exception
                            decIEPS = 0.0
                        End Try

                    End If


                    'If blnNomina = False Then

                    ''CUALQUIER COMPROBANTE EXCEPTO NOMINA
                    decTotal = (((decSubtotal - decDescuentos) + decTraslados) - decRetenciones)
                    decTotalGasolinero = decTotal - decIEPS

                    If decTotal = _total Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El cálculo del total es válido."
                    ElseIf decTotalGasolinero = _total Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del total es válido para sector con IEPS."
                    ElseIf (_total - decTotal) > -1 AndAlso (_total - decTotal) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del total es válido, aunque contiene redondeo."
                    ElseIf (_total - decTotalGasolinero) > -1 AndAlso (_total - decTotalGasolinero) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del total es válido para sector con IEPS."
                    ElseIf (decTotal <> _total) And (decTraslados = 0 And decRetenciones = 0) Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El cálculo del total no es válido por impuestos."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El cálculo del total no es válido."
                    End If

                    'Else

                    '    ''EXCLUSIVO NOMINA
                    '    decTotal = ((decSubtotal - decDescuentos) - decRetenciones)

                    '    If decTotal = _total Then
                    '        _cValidacionFormula.EstadoId = "1"
                    '        _cValidacionFormula.Estado = _rValido
                    '        _cValidacionFormula.InfoResultado = "El cálculo del total es válido."
                    '    ElseIf (_total - decTotal) > -1 AndAlso (_total - decTotal) < 1 Then
                    '        _cValidacionFormula.EstadoId = "3"
                    '        _cValidacionFormula.Estado = _rAlerta
                    '        _cValidacionFormula.InfoResultado = "El cálculo del total es válido, aunque contiene redondeo."
                    '    Else
                    '        _cValidacionFormula.EstadoId = "3"
                    '        _cValidacionFormula.Estado = _rAlerta
                    '        _cValidacionFormula.InfoResultado = "El cálculo del total no es válido."
                    '    End If

                    'End If
            End Select

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            decTotal = Nothing
            decSubtotal = Nothing
            decDescuentos = Nothing
            decTraslados = Nothing
            decRetenciones = Nothing
            _total = Nothing
            decTotalGasolinero = Nothing
            decIEPS = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaImporteEnConcepto(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument, ByVal version As Decimal)
        Dim _cValidacionFormula As ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment
        Dim decCantidad As Decimal = 0.0
        Dim decPUnitario As Decimal = 0.0
        Dim decImporte As Decimal = 0.0
        Dim _importe As Decimal = 0.0

        Try
            For Each _concepto As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).ChildNodes
                _cValidacionFormula = New ValidacionClass
                With _cValidacionFormula
                    .ReglaId = "403"
                    .Nombre = "Validación de Importe en el Concepto"
                    .Descripcion = "Valida que el valor del importe del concepto coincida con la aplicación de la fórmula establecida en el Anexo 20."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Atributo requerido para precisar el importe total de los bienes o servicios del presente concepto. Debe ser equivalente al resultado de multiplicar la cantidad por el valor unitario expresado en el concepto."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If version = 4.0 Then
                    Try
                        decCantidad = _concepto.Attributes("Cantidad").Value
                    Catch ex As Exception
                        decCantidad = 0.0
                    End Try

                    Try
                        decPUnitario = _concepto.Attributes("ValorUnitario").Value
                    Catch ex As Exception
                        decPUnitario = 0.0
                    End Try

                    Try
                        _importe = _concepto.Attributes("Importe").Value
                    Catch ex As Exception
                        _importe = 0.0
                    End Try

                    decImporte = decCantidad * decPUnitario

                    If decImporte = _importe Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El cálculo del importe es válido."
                    ElseIf (_importe - decImporte) > -1 AndAlso (_importe - decImporte) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("Descripcion").Value) & " el cálculo del importe es válido, aunque contiene redondeo."
                    Else
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("Descripcion").Value) & " el cálculo del importe no es válido."
                    End If

                    '' CFDI 3.3
                ElseIf version = 3.3 Then
                    Try
                        decCantidad = _concepto.Attributes("Cantidad").Value
                    Catch ex As Exception
                        decCantidad = 0.0
                    End Try

                    Try
                        decPUnitario = _concepto.Attributes("ValorUnitario").Value
                    Catch ex As Exception
                        decPUnitario = 0.0
                    End Try

                    Try
                        _importe = _concepto.Attributes("Importe").Value
                    Catch ex As Exception
                        _importe = 0.0
                    End Try

                    decImporte = decCantidad * decPUnitario

                    If decImporte = _importe Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El cálculo del importe es válido."
                    ElseIf (_importe - decImporte) > -1 AndAlso (_importe - decImporte) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("Descripcion").Value) & " el cálculo del importe es válido, aunque contiene redondeo."
                    Else
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("Descripcion").Value) & " el cálculo del importe no es válido."
                    End If

                    ''CFDI 3.2
                Else
                    Try
                        decCantidad = _concepto.Attributes("cantidad").Value
                    Catch ex As Exception
                        decCantidad = 0.0
                    End Try

                    Try
                        decPUnitario = _concepto.Attributes("valorUnitario").Value
                    Catch ex As Exception
                        decPUnitario = 0.0
                    End Try

                    Try
                        _importe = _concepto.Attributes("importe").Value
                    Catch ex As Exception
                        _importe = 0.0
                    End Try


                    decImporte = decCantidad * decPUnitario

                    If decImporte = _importe Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El cálculo del importe es válido."
                    ElseIf (_importe - decImporte) > -1 AndAlso (_importe - decImporte) < 1 Then
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("descripcion").Value) & " el cálculo del importe es válido, aunque contiene redondeo."
                    Else
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("descripcion").Value) & " el cálculo del importe no es válido."
                    End If
                End If

                AgregaValidacionAPadre(_mostrarSoloInvalidos, _cValidacionFormula, _xmlResultado, nodoValidacion, _nodo)
                ContabilizaValidacionGrupo(_nodo.ChildNodes(0), _cValidacionFormula.EstadoId)
            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _cValidacionFormula = Nothing
            nodoValidacion = Nothing
            decCantidad = Nothing
            decPUnitario = Nothing
            decImporte = Nothing
            _importe = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaTotalImpuestosTrasladados(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim decTotalTraslados As Decimal = 0.0
        Dim decTraslados As Decimal = 0.0
        Dim blnTotalTrasladosExiste As Boolean = False

        Try
            With _cValidacionFormula
                .ReglaId = "404"
                .Nombre = "Validación del Total de Impuestos Trasladados"
                .Descripcion = "Valida que el valor del total de impuestos trasladados coincida con la aplicación de la fórmula establecida en el Anexo 20."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo opcional para expresar el total de los impuestos trasladados que se desprenden de los conceptos expresados en el comprobante fiscal digital."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            '' CFDI 4.0
            If version = 4.0 Then
                '   TRASLADOS
                Try
                    decTotalTraslados = _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Attributes("TotalImpuestosTrasladados").Value
                    blnTotalTrasladosExiste = True
                Catch ex As Exception
                    decTotalTraslados = 0.0
                    blnTotalTrasladosExiste = False
                End Try

                Try
                    For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                        If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                            Try
                                decTraslados += _traslado.Attributes("Importe").Value
                            Catch ex As Exception
                                decTraslados = decTraslados
                            End Try
                        End If
                    Next
                Catch ex As Exception
                    decTraslados = 0.0
                End Try

                '' CFDI 3.3
            ElseIf version = 3.3 Then
                '   TRASLADOS
                Try
                    decTotalTraslados = _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Attributes("TotalImpuestosTrasladados").Value
                    blnTotalTrasladosExiste = True
                Catch ex As Exception
                    decTotalTraslados = 0.0
                    blnTotalTrasladosExiste = False
                End Try

                Try
                    For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                        If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                            Try
                                decTraslados += _traslado.Attributes("Importe").Value
                            Catch ex As Exception
                                decTraslados = decTraslados
                            End Try
                        End If
                    Next
                Catch ex As Exception
                    decTraslados = 0.0
                End Try

                ''CFDI 3.2
            Else
                '   TRASLADOS
                Try
                    decTotalTraslados = _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Attributes("totalImpuestosTrasladados").Value
                    blnTotalTrasladosExiste = True
                Catch ex As Exception
                    decTotalTraslados = 0.0
                    blnTotalTrasladosExiste = False
                End Try

                Try
                    For Each _traslado As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Traslados", _nmsp).ChildNodes
                        If _traslado.NodeType = XmlNodeType.DocumentFragment OrElse _traslado.NodeType = XmlNodeType.Element Then
                            Try
                                decTraslados += _traslado.Attributes("importe").Value
                            Catch ex As Exception
                                decTraslados = decTraslados
                            End Try
                        End If
                    Next
                Catch ex As Exception
                    decTraslados = 0.0
                End Try

            End If


            If (blnTotalTrasladosExiste = True) And (decTotalTraslados <> decTraslados) Then
                _cValidacionFormula.EstadoId = "3"
                _cValidacionFormula.Estado = _rAlerta
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos trasladados no coincide, esto puede deberse a que no se reflejan los impuestos."
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos trasladados es válido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            decTotalTraslados = Nothing
            decTraslados = Nothing
            blnTotalTrasladosExiste = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaTotalImpuestosRetenidos(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal)
        Dim decTotalRetenidos As Decimal = 0.0
        Dim decRetenidos As Decimal = 0.0
        Dim blnTotalRetenidosExiste As Boolean = False

        Try
            With _cValidacionFormula
                .ReglaId = "405"
                .Nombre = "Validación del Total de Impuestos Retenidos"
                .Descripcion = "Valida que el valor del total de impuestos retenidos coincida con la aplicación de la fórmula establecida en el Anexo 20."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo opcional para expresar el total de los impuestos retenidos que se desprenden de los conceptos expresados en el comprobante fiscal digital."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            ''CFDI 4.0
            If version = 4.0 Then
                '   RETENIDOS
                Try
                    decTotalRetenidos = _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Attributes("TotalImpuestosRetenidos").Value
                    blnTotalRetenidosExiste = True
                Catch ex As Exception
                    decTotalRetenidos = 0.0
                    blnTotalRetenidosExiste = False
                End Try

                Try
                    For Each _retenido As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Retenciones", _nmsp).ChildNodes
                        If _retenido.NodeType = XmlNodeType.DocumentFragment OrElse _retenido.NodeType = XmlNodeType.Element Then
                            Try
                                decRetenidos += _retenido.Attributes("Importe").Value
                            Catch ex As Exception
                                decRetenidos = decRetenidos
                            End Try
                        End If
                    Next
                Catch ex As Exception
                    decRetenidos = 0.0
                End Try

                ''CFDI 3.3
            ElseIf version = 3.3 Then
                '   RETENIDOS
                Try
                    decTotalRetenidos = _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Attributes("TotalImpuestosRetenidos").Value
                    blnTotalRetenidosExiste = True
                Catch ex As Exception
                    decTotalRetenidos = 0.0
                    blnTotalRetenidosExiste = False
                End Try

                Try
                    For Each _retenido As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Retenciones", _nmsp).ChildNodes
                        If _retenido.NodeType = XmlNodeType.DocumentFragment OrElse _retenido.NodeType = XmlNodeType.Element Then
                            Try
                                decRetenidos += _retenido.Attributes("Importe").Value
                            Catch ex As Exception
                                decRetenidos = decRetenidos
                            End Try
                        End If
                    Next
                Catch ex As Exception
                    decRetenidos = 0.0
                End Try

                ''CFDI 3.2
            Else
                '   RETENIDOS
                Try
                    decTotalRetenidos = _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Attributes("totalImpuestosRetenidos").Value
                    blnTotalRetenidosExiste = True
                Catch ex As Exception
                    decTotalRetenidos = 0.0
                    blnTotalRetenidosExiste = False
                End Try

                Try
                    For Each _retenido As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Impuestos", _nmsp).Item("Retenciones", _nmsp).ChildNodes
                        If _retenido.NodeType = XmlNodeType.DocumentFragment OrElse _retenido.NodeType = XmlNodeType.Element Then
                            Try
                                decRetenidos += _retenido.Attributes("importe").Value
                            Catch ex As Exception
                                decRetenidos = decRetenidos
                            End Try
                        End If
                    Next
                Catch ex As Exception
                    decRetenidos = 0.0
                End Try
            End If

            If (blnTotalRetenidosExiste = True) And (decTotalRetenidos <> decRetenidos) Then
                _cValidacionFormula.EstadoId = "3"
                _cValidacionFormula.Estado = _rAlerta
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos retenidos no coincide, esto puede deberse a que no se reflejan los impuestos."
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos retenidos es válido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            decTotalRetenidos = Nothing
            decRetenidos = Nothing
            blnTotalRetenidosExiste = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaTotalImpuestosLocalesTrasladados(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim decTotalTraslados As Decimal = 0.0
        Dim decTraslados As Decimal = 0.0
        Dim blnTrasladosExiste As Boolean = False
        Dim blnTotalTrasladosExiste As Boolean = False

        Try
            With _cValidacionFormula
                .ReglaId = "406"
                .Nombre = "Validación del Total de Impuestos Locales Trasladados"
                .Descripcion = "Valida que el valor del total de impuestos locales trasladados coincida con la aplicación de la fórmula establecida."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para expresar el total de los impuestos locales trasladados en el comprobante fiscal digital."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            '   TRASLADOS
            Try
                decTotalTraslados = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).Attributes("TotaldeTraslados").Value
                blnTotalTrasladosExiste = True
            Catch ex As Exception
                decTotalTraslados = 0.0
                blnTotalTrasladosExiste = False
            End Try

            Try
                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                    If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                        For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                            If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "TrasladosLocales" Then
                                decTraslados += eleImpLocal.Attributes("Importe").Value
                            End If
                        Next
                    End If
                End If
            Catch ex As Exception
                decTraslados = 0.0
            End Try

            If (blnTotalTrasladosExiste = True) And (decTotalTraslados <> decTraslados) Then
                _cValidacionFormula.EstadoId = "3"
                _cValidacionFormula.Estado = _rAlerta
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos locales trasladados no coincide, esto puede deberse a que no se reflejan los impuestos."
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos locales trasladados es válido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            decTotalTraslados = Nothing
            decTraslados = Nothing
            blnTrasladosExiste = Nothing
            blnTotalTrasladosExiste = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaTotalImpuestosLocalesRetenidos(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim decTotalRetenidos As Decimal = 0.0
        Dim decRetenidos As Decimal = 0.0
        Dim blnTotalRetenidosExiste As Boolean = False

        Try
            With _cValidacionFormula
                .ReglaId = "407"
                .Nombre = "Validación del Total de Impuestos Locales Retenidos"
                .Descripcion = "Valida que el valor del total de impuestos locales retenidos coincida con la aplicación de la fórmula establecida."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para expresar el total de los impuestos locales retenidos en el comprobante fiscal digital."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            '   RETENIDOS
            Try
                decTotalRetenidos = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).Attributes("TotaldeRetenciones").Value
                blnTotalRetenidosExiste = True
            Catch ex As Exception
                decTotalRetenidos = 0.0
                blnTotalRetenidosExiste = False
            End Try

            Try
                If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp) IsNot Nothing Then
                    If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales) IsNot Nothing Then
                        For Each eleImpLocal As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("ImpuestosLocales", _nmsp_locales).ChildNodes
                            If eleImpLocal.NodeType = XmlNodeType.Element AndAlso eleImpLocal.LocalName = "RetencionesLocales" Then
                                decRetenidos += eleImpLocal.Attributes("Importe").Value
                            End If
                        Next
                    End If
                End If
            Catch ex As Exception
                decRetenidos = 0.0
            End Try

            If (blnTotalRetenidosExiste = True) And (decTotalRetenidos <> decRetenidos) Then
                _cValidacionFormula.EstadoId = "3"
                _cValidacionFormula.Estado = _rAlerta
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos locales retenidos no coincide, esto puede deberse a que no se reflejan los impuestos."
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El cálculo del total de impuestos locales retenidos es válido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            decTotalRetenidos = Nothing
            decRetenidos = Nothing
            blnTotalRetenidosExiste = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaDescuento(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim decDescuento As Decimal = 0.0
        Dim _descuento As Decimal = 0.0
        Dim _subTotal As Decimal = 0.0

        Try
            With _cValidacionFormula
                .ReglaId = "408"
                .Nombre = "Validación del atributo Descuento del nodo Comprobante"
                .Descripcion = "Se puede registrar el importe total del descuento aplicable antes de impuestos."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar cuando en el concepto exista un descuento, en otro caso se debe omitir este campo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper

                Case "N"

                    If Not _xmlDoc("Comprobante", _nmsp).Attributes("Descuento") Is Nothing Then

                        Try
                            _descuento = _xmlDoc("Comprobante", _nmsp).Attributes("Descuento").Value
                        Catch ex As Exception
                        End Try

                        Try
                            _subTotal = _xmlDoc("Comprobante", _nmsp).Attributes("SubTotal").Value
                        Catch ex As Exception
                        End Try

                        For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).ChildNodes
                            If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                                decDescuento += _nodo.Attributes("Descuento").Value
                            End If
                        Next

                        If Math.Round(decDescuento, 2, MidpointRounding.AwayFromZero) = _descuento AndAlso _descuento <= _subTotal Then
                            _cValidacionFormula.EstadoId = "1"
                            _cValidacionFormula.Estado = _rValido
                            _cValidacionFormula.InfoResultado = "El cálculo del Descuento es válido."
                        ElseIf (_descuento - decDescuento) > -1 AndAlso (_descuento - decDescuento) < 1 Then
                            _cValidacionFormula.EstadoId = "3"
                            _cValidacionFormula.Estado = _rAlerta
                            _cValidacionFormula.InfoResultado = "El cálculo del Descuento es válido, aunque contiene redondeo."
                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "El cálculo del Descuento del nodo Comprobante no coincide con las suma de los descuentos del nodo Conceptos."
                        End If

                    Else
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo Descuento es válido."
                    End If

            End Select

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            decDescuento = Nothing
            _descuento = Nothing
            _subTotal = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaMoneda(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim _moneda As String = ""

        Try
            With _cValidacionFormula
                .ReglaId = "409"
                .Nombre = "Validación del atributo Moneda del nodo Comprobante"
                .Descripcion = "Se debe registrar el valor ""MXN""."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar el valor ""MXN""."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper

                Case "N"

                    If Not _xmlDoc("Comprobante", _nmsp).Attributes("Moneda") Is Nothing Then

                        Try
                            _moneda = _xmlDoc("Comprobante", _nmsp).Attributes("Moneda").Value
                        Catch ex As Exception
                        End Try

                        If _moneda <> "" Then

                            If _moneda.ToUpper = "MXN" Then
                                _cValidacionFormula.EstadoId = "1"
                                _cValidacionFormula.Estado = _rValido
                                _cValidacionFormula.InfoResultado = "El atributo Moneda es válido."
                            Else
                                _cValidacionFormula.EstadoId = "2"
                                _cValidacionFormula.Estado = _rInvalido
                                _cValidacionFormula.InfoResultado = "Se debe registrar el valor ""MXN""."
                            End If

                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "Se debe registrar el valor ""MXN""."
                        End If

                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El atributo Moneda es requerido. Se debe registrar el valor ""MXN""."
                    End If

            End Select

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _moneda = Nothing
        End Try
    End Sub

    Public Sub GPO4_ValidaTipoCambio(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal version As Decimal, ByVal tipoComprobante As String)

        Try
            With _cValidacionFormula
                .ReglaId = "410"
                .Nombre = "Validación del atributo TipoCambio del nodo Comprobante"
                .Descripcion = "Este campo no debe existir"
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Este campo no debe existir"
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case tipoComprobante.ToUpper

                Case "N"

                    If Not _xmlDoc("Comprobante", _nmsp).Attributes("TipoCambio") Is Nothing Then
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "Este campo no debe existir."
                    Else
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo TipoCambio no debe existir."
                    End If

            End Select

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        End Try
    End Sub

#Region "Formulas para Nómina"

    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalSueldo(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalExento As Decimal = 0
        Dim _totalGravado As Decimal = 0
        Dim _sumaTotal As Decimal = 0
        Dim _totalSueldo As Decimal = 0
        Dim nodoPercepciones As XmlNodeList
        Dim _tipoPercepcion As String = ""

        Try
            With _cValidacionFormula
                .ReglaId = "411"
                .Nombre = "Validación del atributo TotalSueldos del nodo Nomina12:Percepciones."
                .Descripcion = "Es el total de las percepciones brutas (gravadas y exentas) por sueldos y salarios y conceptos asimilados a salarios."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es el total de las percepciones brutas (gravadas y exentas) por sueldos y salarios y conceptos asimilados a salarios."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalSueldos") Is Nothing Then

                nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

                For Each percepcion In nodoPercepciones
                    _tipoPercepcion = percepcion.Attributes("TipoPercepcion").Value.Trim

                    If _tipoPercepcion <> "022" Or _tipoPercepcion <> "023" Or _tipoPercepcion <> "025" Or _tipoPercepcion <> "044" Or _tipoPercepcion <> "039" Then
                        _totalExento += percepcion.Attributes("ImporteExento").Value.Trim
                        _totalGravado += percepcion.Attributes("ImporteGravado").Value.Trim
                    End If

                Next

                _sumaTotal = _totalExento + _totalGravado

                Try
                    _totalSueldo = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalSueldos").Value.Trim
                Catch ex As Exception
                End Try

                If _totalSueldo = _sumaTotal Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalSueldos del nodo Nomina12:Percepciones es válido."
                ElseIf (_totalSueldo - _sumaTotal > -1) Or (_totalSueldo - _sumaTotal < 1) Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalSueldos es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalSueldos no es válido. Es el total de las percepciones brutas (gravadas y exentas)."
                End If
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo TotalSueldos del nodo Nomina12:Percepciones es válido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalExento = Nothing
            _totalGravado = Nothing
            _sumaTotal = Nothing
            _totalSueldo = Nothing
            nodoPercepciones = Nothing
            _tipoPercepcion = Nothing
        End Try
    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalSeparacionIndemnizacion(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalExento As Decimal = 0
        Dim _totalGravado As Decimal = 0
        Dim _sumaTotal As Decimal = 0
        Dim _totalSeparacionIndemnizacion As Decimal = 0
        Dim nodoPercepciones As XmlNodeList
        Dim _tipoPercepcion As String = ""

        Try
            With _cValidacionFormula
                .ReglaId = "412"
                .Nombre = "Validación del atributo TotalSeparacionIndemnizacion del nodo Nomina12:Percepciones."
                .Descripcion = "Es la suma del importe exento y gravado de las claves percepción ""22"" Prima por Antigüedad, ""023"" Pagos por separación y ""025"" Indemnizaciones."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es la suma del importe exento y gravado de las claves percepción ""22"" Prima por Antigüedad, ""023"" Pagos por separación y ""025"" Indemnizaciones."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalSeparacionIndemnizacion") Is Nothing Then

                nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

                For Each percepcion In nodoPercepciones
                    _tipoPercepcion = percepcion.Attributes("TipoPercepcion").Value.Trim

                    If _tipoPercepcion = "022" Or _tipoPercepcion = "023" Or _tipoPercepcion = "025" Then
                        _totalExento += percepcion.Attributes("ImporteExento").Value.Trim
                        _totalGravado += percepcion.Attributes("ImporteGravado").Value.Trim
                    End If

                Next

                _sumaTotal = _totalExento + _totalGravado

                Try
                    _totalSeparacionIndemnizacion = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalSeparacionIndemnizacion").Value.Trim
                Catch ex As Exception
                End Try

                If _totalSeparacionIndemnizacion = _sumaTotal Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalSueldos del nodo Nomina12:Percepciones es válido."
                ElseIf (_totalSeparacionIndemnizacion - _sumaTotal > -1) Or (_totalSeparacionIndemnizacion - _sumaTotal < 1) Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalSeparacionIndemnizacion es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalSeparacionIndemnizacion no es válido. Es la suma del importe exento y gravado de las claves percepción ""22"", ""023"" y ""025""."
                End If
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo TotalSeparacionIndemnizacion del nodo Nomina12:Percepciones es válido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalExento = Nothing
            _totalGravado = Nothing
            _sumaTotal = Nothing
            _totalSeparacionIndemnizacion = Nothing
            nodoPercepciones = Nothing
            _tipoPercepcion = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalJubilacionPensionRetiro(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalExento As Decimal = 0
        Dim _totalGravado As Decimal = 0
        Dim _sumaTotal As Decimal = 0
        Dim _totalJubilacionPensionRetiro As Decimal = 0
        Dim nodoPercepciones As XmlNodeList
        Dim _tipoPercepcion As String = ""

        Try
            With _cValidacionFormula
                .ReglaId = "413"
                .Nombre = "Validación del atributo TotalJubilacionPensionRetiro del nodo Nomina12:Percepciones."
                .Descripcion = "Es la suma del importe exento y gravado de las claves percepción ""39"" Jubilaciones, pensiones o haberes de retiro en una exhibición y ""044"" Jubilaciones, pensiones o haberes de retiro en parcialidades."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es la suma del importe exento y gravado de las claves percepción ""39"" Jubilaciones, pensiones o haberes de retiro en una exhibición y ""044"" Jubilaciones, pensiones o haberes de retiro en parcialidades."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalJubilacionPensionRetiro") Is Nothing Then

                nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

                For Each percepcion In nodoPercepciones
                    _tipoPercepcion = percepcion.Attributes("TipoPercepcion").Value.Trim

                    If _tipoPercepcion = "039" Or _tipoPercepcion = "044" Then
                        _totalExento += percepcion.Attributes("ImporteExento").Value.Trim
                        _totalGravado += percepcion.Attributes("ImporteGravado").Value.Trim
                    End If

                Next

                _sumaTotal = _totalExento + _totalGravado

                Try
                    _totalJubilacionPensionRetiro = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalJubilacionPensionRetiro").Value.Trim
                Catch ex As Exception
                End Try

                If _totalJubilacionPensionRetiro = _sumaTotal Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalJubilacionPensionRetiro del nodo Nomina12:Percepciones es válido."
                ElseIf (_totalJubilacionPensionRetiro - _sumaTotal > -1) Or (_totalJubilacionPensionRetiro - _sumaTotal < 1) Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalJubilacionPensionRetiro es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalJubilacionPensionRetiro no es válido. Es la suma del importe exento y gravado de las claves percepción ""39"" y ""044""."
                End If
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo TotalJubilacionPensionRetiro del nodo Nomina12:Percepciones es válido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalExento = Nothing
            _totalGravado = Nothing
            _sumaTotal = Nothing
            _totalJubilacionPensionRetiro = Nothing
            nodoPercepciones = Nothing
            _tipoPercepcion = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalGravado(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalGravado As Decimal = 0
        Dim _sumaTotalGravado As Decimal = 0
        Dim nodoPercepciones As XmlNodeList

        Try
            With _cValidacionFormula
                .ReglaId = "414"
                .Nombre = "Validación del atributo TotalGravado del nodo Nomina12:Percepciones."
                .Descripcion = "Es la suma de todas las percepciones gravadas que se relacionan en el comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es la suma de todas las percepciones gravadas que se relacionan en el comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalGravado") Is Nothing Then

                nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

                For Each percepcion In nodoPercepciones

                    _sumaTotalGravado += percepcion.Attributes("ImporteGravado").Value.Trim

                Next

                Try
                    _totalGravado = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalGravado").Value.Trim
                Catch ex As Exception
                End Try

                If _totalGravado = _sumaTotalGravado Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalGravado del nodo Nomina12:Percepciones es válido."
                ElseIf (_totalGravado - _sumaTotalGravado > -1) Or (_totalGravado - _sumaTotalGravado < 1) Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalGravado es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalGravado no es válido. Es la suma de los importes gravados no cuadra con el TotalGravado."
                End If
            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo TotalGravado del nodo Nomina12:Percepciones es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalGravado = Nothing
            _sumaTotalGravado = Nothing
            nodoPercepciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalExento(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalExento As Decimal = 0
        Dim _sumaTotalExento As Decimal = 0
        Dim nodoPercepciones As XmlNodeList

        Try
            With _cValidacionFormula
                .ReglaId = "415"
                .Nombre = "Validación del atributo TotalExento del nodo Nomina12:Percepciones."
                .Descripcion = "Es la suma de todas las percepciones gravadas que se relacionan en el comprobante."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Es la suma de todas las percepciones gravadas que se relacionan en el comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalExento") Is Nothing Then

                nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

                For Each percepcion In nodoPercepciones

                    _sumaTotalExento += percepcion.Attributes("ImporteGravado").Value.Trim

                Next

                Try
                    _totalExento = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Attributes("TotalExento").Value.Trim
                Catch ex As Exception
                End Try

                If _totalExento = _sumaTotalExento Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalExento del nodo Nomina12:Percepciones es válido."
                ElseIf (_totalExento - _sumaTotalExento > -1) Or (_totalExento - _sumaTotalExento < 1) Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalExento es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalExento no es válido. Es la suma de los importes exentos no cuadra con el TotalExento."
                End If
            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo TotalExento del nodo Nomina12:Percepciones es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalExento = Nothing
            _sumaTotalExento = Nothing
            nodoPercepciones = Nothing
        End Try

    End Sub

#Region "Percepciones"

    '///Percepcion
    Public Sub GPO4_Valida_Nomina12_Percepciones_TipoPercepcion(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _tipoPercepcion As String = ""
        Dim nodoPercepciones As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "416"
                    .Nombre = "Validación del atributo TipoPercepcion del nodo Nomina12:Percepciones."
                    .Descripcion = "Se debe registrar la clave del tipo de percepción bajo la cual se clasifica cada una de las percepciones pagadas al trabajador."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Las diferentes claves de tipos de percepciones se encuentran incluidas en el catálogo c_TipoPercepción publicado en el Portal del SAT."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not percepcion.Attributes("TipoPercepcion") Is Nothing Then

                    Try
                        _tipoPercepcion = percepcion.Attributes("TipoPercepcion").Value.Trim
                    Catch ex As Exception
                    End Try

                    If ObtieneTipoPercepcion(_tipoPercepcion) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo TipoPercepcion del nodo Nomina12:Percepciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El atributo TipoPercepcion no se encuentra incluida en el catálogo c_TipoPercepción publicado en el Portal del SAT."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo TipoPercepcion del nodo Nomina12:Percepciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _tipoPercepcion = Nothing
            nodoPercepciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_Clave(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _clave As String = ""
        Dim nodoPercepciones As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "417"
                    .Nombre = "Validación del atributo Clave del nodo Nomina12:Percepciones."
                    .Descripcion = "Se debe registrar la clave de control interno que asigna el patrón a cada  percepción de nómina propia de su contabilidad."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Clave de percepción de nómina asignada internamente por el empleador."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not percepcion.Attributes("Clave") Is Nothing Then

                    Try
                        _clave = percepcion.Attributes("Clave").Value.Trim
                    Catch ex As Exception
                    End Try

                    If Valida_Clave(_clave) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo Clave del nodo Nomina12:Percepciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El valor del atributo Clave no se conforma de 3 a 15 caracteres. Verifique se se cumpla con las disposición establecida por el SAT"
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo Clave del nodo Nomina12:Percepciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _clave = Nothing
            nodoPercepciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_Concepto(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _concepto As String = ""
        Dim _tipoPercepcion As String = ""
        Dim _conceptoPercepcion As String = ""
        Dim nodoPercepciones As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "418"
                    .Nombre = "Validación del atributo Concepto del nodo Nomina12:Percepciones."
                    .Descripcion = "Se debe registrar la descripción de cada uno de los conceptos de percepción."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Se ingresa el nombre o descripción específica que dé el patrón de cada uno de los  conceptos de percepción pagado al trabador que corresponda."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not percepcion.Attributes("Concepto") Is Nothing Then

                    Try
                        _concepto = percepcion.Attributes("Concepto").Value.Trim
                    Catch ex As Exception
                    End Try

                    Try
                        _tipoPercepcion = percepcion.Attributes("TipoPercepcion").Value.Trim
                    Catch ex As Exception
                    End Try

                    Try
                        _conceptoPercepcion = ObtieneTipoPercepcionPorConcepto(_tipoPercepcion)
                    Catch ex As Exception
                    End Try

                    If _conceptoPercepcion.ToUpper.Contains(_concepto.ToUpper) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo Concepto del nodo Nomina12:Percepciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El valor del atributo debe tener relación y sea concordante con la descripción con el catálogo c_TipoPercepcion."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo Concepto del nodo Nomina12:Percepciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _concepto = Nothing
            _tipoPercepcion = Nothing
            _conceptoPercepcion = Nothing
            nodoPercepciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_ImporteGravado(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _importeGravado As Decimal = 0
        Dim nodoPercepciones As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "419"
                    .Nombre = "Validación del atributo ImporteGravado del nodo Nomina12:Percepciones."
                    .Descripcion = "Se debe registrar el importe gravado por cada concepto de percepción pagada al trabajador de conformidad con las disposiciones fiscales aplicables."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Se debe registrar el importe gravado por cada concepto de percepción pagada al trabajador de conformidad con las disposiciones fiscales aplicables."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not percepcion.Attributes("ImporteGravado") Is Nothing Then

                    Try
                        _importeGravado = percepcion.Attributes("ImporteGravado").Value.Trim
                    Catch ex As Exception
                    End Try

                    If _importeGravado > 0 Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo ImporteGravado del nodo Nomina12:Percepciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El valor ImporteGravado debe ser mayor a 0."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo ImporteGravado del nodo Nomina12:Percepciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _importeGravado = Nothing
            nodoPercepciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_ImporteExento(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _importeExento As Decimal = 0
        Dim nodoPercepciones As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "420"
                    .Nombre = "Validación del atributo ImporteExento del nodo Nomina12:Percepciones."
                    .Descripcion = "Se debe registrar el importe gravado por cada concepto de percepción pagada al trabajador de conformidad con las disposiciones fiscales aplicables."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Se debe registrar el importe gravado por cada concepto de percepción pagada al trabajador de conformidad con las disposiciones fiscales aplicables."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not percepcion.Attributes("ImporteExento") Is Nothing Then

                    Try
                        _importeExento = percepcion.Attributes("ImporteExento").Value.Trim
                    Catch ex As Exception
                    End Try

                    If _importeExento > 0 Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo ImporteExento del nodo Nomina12:Percepciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El valor ImporteExento debe ser mayor a 0."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo ImporteExento del nodo Nomina12:Percepciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _importeExento = Nothing
            nodoPercepciones = Nothing
        End Try

    End Sub

    '///nodo AccionesOTitulos
    Public Sub GPO4_Valida_Nomina12_Percepciones_ValorMercado(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _valorMercado As Decimal = 0
        Dim nodoPercepciones As XmlNodeList
        Dim nodoAccionesOTitulos As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones

                Try
                    nodoAccionesOTitulos = percepcion.SelectNodes("/nomina12:AccionesOTitulos", vManager)

                    For Each accionTitulo In nodoAccionesOTitulos

                        _cValidacionFormula = New ValidacionClass
                        With _cValidacionFormula
                            .ReglaId = "421"
                            .Nombre = "Validación del atributo ValorMercado del nodo Nomina12:Percepciones."
                            .Descripcion = "Se debe registrar el valor de mercado de las acciones o títulos valor que representan bienes."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Se debe registrar el valor de mercado de las acciones o títulos valor que representan bienes."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        Try
                            _valorMercado = accionTitulo.Attributes("ValorMercado").Value.Trim
                        Catch ex As Exception
                        End Try

                        If _valorMercado > 0 Then
                            _cValidacionFormula.EstadoId = "1"
                            _cValidacionFormula.Estado = _rValido
                            _cValidacionFormula.InfoResultado = "El atributo ValorMercado del nodo Nomina12:Percepciones es válido."
                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "El valor ValorMercado debe ser mayor a 0."
                        End If
                    Next
                Catch ex As Exception
                End Try

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _valorMercado = Nothing
            nodoPercepciones = Nothing
            nodoAccionesOTitulos = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_PrecioAlOtorgarse(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _precioAlOtorgarse As Decimal = 0
        Dim nodoPercepciones As XmlNodeList
        Dim nodoAccionesOTitulos As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones

                Try
                    nodoAccionesOTitulos = percepcion.SelectNodes("/nomina12:AccionesOTitulos", vManager)

                    For Each accionTitulo In nodoAccionesOTitulos

                        _cValidacionFormula = New ValidacionClass
                        With _cValidacionFormula
                            .ReglaId = "422"
                            .Nombre = "Validación del atributo PrecioAlOtorgarse del nodo Nomina12:Percepciones."
                            .Descripcion = "Se debe registrar el precio establecido al otorgarse la opción de la adquisición de las acciones o títulos valor."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Se debe registrar el precio establecido al otorgarse la opción de la adquisición de las acciones o títulos valor."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        Try
                            _precioAlOtorgarse = accionTitulo.Attributes("PrecioAlOtorgarse").Value.Trim
                        Catch ex As Exception
                        End Try

                        If _precioAlOtorgarse > 0 Then
                            _cValidacionFormula.EstadoId = "1"
                            _cValidacionFormula.Estado = _rValido
                            _cValidacionFormula.InfoResultado = "El atributo PrecioAlOtorgarse del nodo Nomina12:Percepciones es válido."
                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "El valor PrecioAlOtorgarse debe ser mayor a 0."
                        End If
                    Next
                Catch ex As Exception
                End Try

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _precioAlOtorgarse = Nothing
            nodoPercepciones = Nothing
            nodoAccionesOTitulos = Nothing
        End Try

    End Sub

    '///nodo HorasExtra
    Public Sub GPO4_Valida_Nomina12_Percepciones_Dias(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _dias As Int16 = 0
        Dim nodoPercepciones As XmlNodeList
        Dim nodoHorasExtra As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones

                If percepcion.Attributes("TipoPercepcion").Value.Trim = "019" Then

                    Try
                        nodoHorasExtra = percepcion.SelectNodes("/nomina12:HorasExtra", vManager)

                        For Each horaExtra In nodoHorasExtra

                            _cValidacionFormula = New ValidacionClass
                            With _cValidacionFormula
                                .ReglaId = "423"
                                .Nombre = "Validación del atributo Dias del nodo Nomina12:HorasExtra."
                                .Descripcion = "Se debe registrar el número de días en que el trabajador laboró horas extra adicionales a su jornada normal de trabajo."
                                .BaseFundamento = _FundamentoDefault
                                .Fundamento = "Se debe registrar el número de días en que el trabajador laboró horas extra adicionales a su jornada normal de trabajo."
                                .Estado = "Sin Validar"
                                .EstadoId = "0"
                                .InfoTecnica = ""
                                .InfoResultado = ""
                                .ErrorDesc = "False"
                            End With

                            Try
                                _dias = horaExtra.Attributes("Dias").Value.Trim
                            Catch ex As Exception
                            End Try

                            If _dias > 1 Then
                                _cValidacionFormula.EstadoId = "1"
                                _cValidacionFormula.Estado = _rValido
                                _cValidacionFormula.InfoResultado = "El atributo Dias del nodo Nomina12:HorasExtra es válido."
                            Else
                                _cValidacionFormula.EstadoId = "2"
                                _cValidacionFormula.Estado = _rInvalido
                                _cValidacionFormula.InfoResultado = "El valor Dias del nodo Nomina12:HorasExtra debe ser mayor a 1."
                            End If
                        Next
                    Catch ex As Exception
                    End Try

                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _dias = Nothing
            nodoPercepciones = Nothing
            nodoHorasExtra = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_TipoHoras(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _tipoHoras As String = ""
        Dim nodoPercepciones As XmlNodeList
        Dim nodoHorasExtra As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones

                Try
                    nodoHorasExtra = percepcion.SelectNodes("/nomina12:HorasExtra", vManager)

                    For Each horaExtra In nodoHorasExtra

                        _cValidacionFormula = New ValidacionClass
                        With _cValidacionFormula
                            .ReglaId = "424"
                            .Nombre = "Validación del atributo TipoHoras del nodo Nomina12:HorasExtra."
                            .Descripcion = "Se debe registrar el número de horas extra que laboró el trabajador adicionales a su jornada normal de trabajo."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Las diferentes claves de tipos de horas extra se encuentran incluidos en el catálogo c_TipoHoras publicado en el Portal del SAT."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        Try
                            _tipoHoras = horaExtra.Attributes("TipoHoras").Value.Trim
                        Catch ex As Exception
                        End Try

                        If _tipoHoras = "01" Or _tipoHoras = "02" Or _tipoHoras = "03" Then
                            _cValidacionFormula.EstadoId = "1"
                            _cValidacionFormula.Estado = _rValido
                            _cValidacionFormula.InfoResultado = "El atributo TipoHoras del nodo Nomina12:HorasExtra es válido."
                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "El valor TipoHoras del nodo Nomina12:HorasExtra debe contener las claves ""01"", ""02"" o ""03"" del catálogo c_TipoHoras publicado por en el Portal del SAT."
                        End If
                    Next
                Catch ex As Exception
                End Try

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _tipoHoras = Nothing
            nodoPercepciones = Nothing
            nodoHorasExtra = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_HorasExtra(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _horasExtra As Int16 = 0
        Dim nodoPercepciones As XmlNodeList
        Dim nodoHorasExtra As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones

                Try
                    nodoHorasExtra = percepcion.SelectNodes("/nomina12:HorasExtra", vManager)

                    For Each horaExtra In nodoHorasExtra

                        _cValidacionFormula = New ValidacionClass
                        With _cValidacionFormula
                            .ReglaId = "425"
                            .Nombre = "Validación del atributo HorasExtra del nodo Nomina12:HorasExtra."
                            .Descripcion = "Se debe registrar el número de horas extra que laboró el trabajador adicionales a su jornada normal de trabajo."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Se deben considerar el número de horas extra completas y en caso de tener fracciones se deben redondear."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        Try
                            _horasExtra = horaExtra.Attributes("HorasExtra").Value.Trim
                        Catch ex As Exception
                        End Try

                        If _horasExtra > 1 Then
                            _cValidacionFormula.EstadoId = "1"
                            _cValidacionFormula.Estado = _rValido
                            _cValidacionFormula.InfoResultado = "El atributo HorasExtra del nodo Nomina12:HorasExtra es válido."
                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "El valor HorasExtra del nodo Nomina12:HorasExtra debe ser mayor a 1"
                        End If
                    Next
                Catch ex As Exception
                End Try

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _horasExtra = Nothing
            nodoPercepciones = Nothing
            nodoHorasExtra = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_ImportePagado(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _importePagado As Decimal = 0
        Dim nodoPercepciones As XmlNodeList
        Dim nodoHorasExtra As XmlNodeList

        Try

            nodoPercepciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Percepciones/nomina12:Percepcion", vManager)

            For Each percepcion In nodoPercepciones

                Try
                    nodoHorasExtra = percepcion.SelectNodes("/nomina12:HorasExtra", vManager)

                    For Each horaExtra In nodoHorasExtra

                        _cValidacionFormula = New ValidacionClass
                        With _cValidacionFormula
                            .ReglaId = "426"
                            .Nombre = "Validación del atributo ImportePagado del nodo Nomina12:HorasExtra."
                            .Descripcion = "Se debe registrar el importe pagado por las horas extra que laboró el trabajador adicionales a su jornada normal de trabajo."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Se debe registrar el importe pagado por las horas extra que laboró el trabajador adicionales a su jornada normal de trabajo."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        Try
                            _importePagado = horaExtra.Attributes("ImportePagado").Value.Trim
                        Catch ex As Exception
                        End Try

                        If _importePagado > 0 Then
                            _cValidacionFormula.EstadoId = "1"
                            _cValidacionFormula.Estado = _rValido
                            _cValidacionFormula.InfoResultado = "El atributo ImportePagado del nodo Nomina12:HorasExtra es válido."
                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "El valor ImportePagado del nodo Nomina12:HorasExtra debe ser mayor a 0"
                        End If
                    Next
                Catch ex As Exception
                End Try

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _importePagado = Nothing
            nodoPercepciones = Nothing
            nodoHorasExtra = Nothing
        End Try

    End Sub

    '///nodo JubilacionPensionRetiro
    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalUnaExhibicion(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalParcialidad As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "427"
                .Nombre = "Validación del atributo TotalUnaExhibicion del nodo Nomina12:JubilacionPensionRetiro."
                .Descripcion = "Se debe registrar el importe pagado por las horas extra que laboró el trabajador adicionales a su jornada normal de trabajo."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar el importe pagado por las horas extra que laboró el trabajador adicionales a su jornada normal de trabajo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("TotalUnaExhibicion") Is Nothing Then

                Try
                    _totalParcialidad = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("TotalUnaExhibicion").Value.Trim
                Catch ex As Exception
                End Try

                If _totalParcialidad > 0 Then
                    If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("MontoDiario") Is Nothing AndAlso _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("TotalParcialidad") Is Nothing Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo TotalUnaExhibicion del nodo Nomina12:JubilacionPensionRetiro es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "Los campos MontoDiario y TotalParcialidad no deben existir."
                    End If
                End If

            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo TotalUnaExhibicion del nodo Nomina12:JubilacionPensionRetiro es opcional."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalParcialidad = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalParcialidad(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalParcialidad As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "428"
                .Nombre = "Validación del atributo TotalParcialidad del nodo Nomina12:JubilacionPensionRetiro."
                .Descripcion = "Se puede registrar el monto del pago entregado al trabajador cuando éste se efectúe en parcialidade."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "En este caso el campo MontoDiario debe existir y por ende el campo TotalUnaExhibicion no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("TotalParcialidad") Is Nothing Then

                If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("MontoDiario") Is Nothing Then

                    If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("TotalUnaExhibicion") Is Nothing Then

                        Try
                            _totalParcialidad = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("TotalParcialidad").Value.Trim
                        Catch ex As Exception
                        End Try

                        If _totalParcialidad > 0 Then
                            _cValidacionFormula.EstadoId = "1"
                            _cValidacionFormula.Estado = _rValido
                            _cValidacionFormula.InfoResultado = "El atributo TotalParcialidad del nodo Nomina12:JubilacionPensionRetiro es válido."
                        Else
                            _cValidacionFormula.EstadoId = "2"
                            _cValidacionFormula.Estado = _rInvalido
                            _cValidacionFormula.InfoResultado = "El atributo TotalParcialidad del nodo Nomina12:JubilacionPensionRetiro es Inválido. Se debe registrar una valor mayor a 0."
                        End If

                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "Se registro el campo TotalUnaExhibicion, pero por ende no deben existir."

                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Se registro el campo MontoDiario debe existir."
                End If

            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo TotalParcialidad del nodo Nomina12:JubilacionPensionRetiro es opcional."
            End If


        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalParcialidad = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_MontoDiario(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _montoDiario As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "429"
                .Nombre = "Validación del atributo MontoDiario del nodo Nomina12:JubilacionPensionRetiro."
                .Descripcion = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("MontoDiario") Is Nothing Then

                Try
                    _montoDiario = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("MontoDiario").Value.Trim
                Catch ex As Exception
                End Try

                If _montoDiario > 0 Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo MontoDiario del nodo Nomina12:JubilacionPensionRetiro es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Los atributo MontoDiario del nodo Nomina12:JubilacionPensionRetiro de ser mayor a 0."

                End If

            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo MontoDiario del nodo Nomina12:JubilacionPensionRetiro es opcional."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _montoDiario = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_IngresoAcumulable(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _ingresoAcumulable As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "429"
                .Nombre = "Validación del atributo IngresoAcumulable del nodo Nomina12:JubilacionPensionRetiro."
                .Descripcion = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("IngresoAcumulable") Is Nothing Then

                Try
                    _ingresoAcumulable = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("IngresoAcumulable").Value.Trim
                Catch ex As Exception
                End Try

                If _ingresoAcumulable > 0 Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo IngresoAcumulable del nodo Nomina12:JubilacionPensionRetiro es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Los atributo IngresoAcumulable del nodo Nomina12:JubilacionPensionRetiro de ser mayor a 0."

                End If

            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo IngresoAcumulable del nodo Nomina12:JubilacionPensionRetiro es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _ingresoAcumulable = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_IngresoNoAcumulable(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _ingresoNoAcumulable As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "430"
                .Nombre = "Validación del atributo IngresoNoAcumulable del nodo Nomina12:JubilacionPensionRetiro."
                .Descripcion = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("IngresoNoAcumulable") Is Nothing Then

                Try
                    _ingresoNoAcumulable = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("JubilacionPensionRetiro", _nmsp_Nomina12).Attributes("IngresoNoAcumulable").Value.Trim
                Catch ex As Exception
                End Try

                If _ingresoNoAcumulable >= 0 Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo IngresoNoAcumulable del nodo Nomina12:JubilacionPensionRetiro es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Los atributo IngresoNoAcumulable del nodo Nomina12:JubilacionPensionRetiro de ser mayor a igual a 0."

                End If

            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo IngresoNoAcumulable del nodo Nomina12:JubilacionPensionRetiro es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _ingresoNoAcumulable = Nothing
        End Try

    End Sub

    '///nodo SeparacionIndemnizacion
    Public Sub GPO4_Valida_Nomina12_Percepciones_TotalPagado(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalPagado As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "431"
                .Nombre = "Validación del atributo TotalPagado del nodo Nomina12:SeparacionIndemnizacion."
                .Descripcion = "Se debe registrar el monto total pagado al trabajador por concepto de separación o indemnización."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar el monto total pagado al trabajador por concepto de separación o indemnización."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("TotalPagado") Is Nothing Then

                Try
                    _totalPagado = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("TotalPagado").Value.Trim
                Catch ex As Exception
                End Try

                If _totalPagado > 0 Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalPagado del nodo Nomina12:SeparacionIndemnizacion es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Los atributo TotalPagado del nodo Nomina12:SeparacionIndemnizacion de ser mayor a igual a 0."

                End If

            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo TotalPagado del nodo Nomina12:SeparacionIndemnizacion es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalPagado = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_NumAniosServicio(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _numAnioServicio As Int16 = 0

        Try

            With _cValidacionFormula
                .ReglaId = "432"
                .Nombre = "Validación del atributo NumAñosServicio del nodo Nomina12:SeparacionIndemnizacion."
                .Descripcion = "Se debe registrar el número de años de servicio que laboró el trabajador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Toda fracción de más de 6 meses se considera un año completo, por lo que debe redondearlo al entero inmediato superior."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("NumAñosServicio") Is Nothing Then

                Try
                    _numAnioServicio = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("NumAñosServicio").Value.Trim
                Catch ex As Exception
                End Try

                If _numAnioServicio >= 0 AndAlso (_numAnioServicio / 1) = _numAnioServicio Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo NumAñosServicio del nodo Nomina12:SeparacionIndemnizacion es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo NumAñosServicio del nodo Nomina12:SeparacionIndemnizacion de ser mayor a igual a 0 y no se consideran valores con decimales."

                End If

            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo NumAñosServicio del nodo Nomina12:SeparacionIndemnizacion es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _numAnioServicio = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_UltimoSueldoMensOrd(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _ultimoSueldoMensOrd As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "433"
                .Nombre = "Validación del atributo UltimoSueldoMensOrd del nodo Nomina12:SeparacionIndemnizacion."
                .Descripcion = "Se debe registrar el último sueldo mensual ordinario percibido por el trabajador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar el último sueldo mensual ordinario percibido por el trabajador."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("UltimoSueldoMensOrd") Is Nothing Then

                Try
                    _ultimoSueldoMensOrd = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("UltimoSueldoMensOrd").Value.Trim
                Catch ex As Exception
                End Try

                If _ultimoSueldoMensOrd > 0 Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo UltimoSueldoMensOrd del nodo Nomina12:SeparacionIndemnizacion es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo UltimoSueldoMensOrd del nodo Nomina12:SeparacionIndemnizacion de ser mayor a 0."

                End If

            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo UltimoSueldoMensOrd del nodo Nomina12:SeparacionIndemnizacion es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _ultimoSueldoMensOrd = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_SeparacionIndemnizacion_IngresoAcumulable(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _ingresoAcumulable As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "434"
                .Nombre = "Validación del atributo IngresoAcumulable del nodo Nomina12:SeparacionIndemnizacion."
                .Descripcion = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("IngresoAcumulable") Is Nothing Then

                Try
                    _ingresoAcumulable = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("IngresoAcumulable").Value.Trim
                Catch ex As Exception
                End Try

                If _ingresoAcumulable > 0 Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo IngresoAcumulable del nodo Nomina12:SeparacionIndemnizacion es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Los atributo IngresoAcumulable del nodo Nomina12:SeparacionIndemnizacion de ser mayor a 0."

                End If

            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo IngresoAcumulable del nodo Nomina12:SeparacionIndemnizacion es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _ingresoAcumulable = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Percepciones_SeparacionIndemnizacion_IngresoNoAcumulable(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _ingresoNoAcumulable As Decimal = 0

        Try

            With _cValidacionFormula
                .ReglaId = "435"
                .Nombre = "Validación del atributo IngresoNoAcumulable del nodo Nomina12:SeparacionIndemnizacion."
                .Descripcion = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el monto diario percibido por el trabajador por jubilación, pensiones o haberes de retiro cuando el pago se realiza en parcialidades."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("IngresoNoAcumulable") Is Nothing Then

                Try
                    _ingresoNoAcumulable = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Percepciones", _nmsp_Nomina12).Item("SeparacionIndemnizacion", _nmsp_Nomina12).Attributes("IngresoNoAcumulable").Value.Trim
                Catch ex As Exception
                End Try

                If _ingresoNoAcumulable >= 0 Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo IngresoNoAcumulable del nodo Nomina12:SeparacionIndemnizacion es válido."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Los atributo IngresoNoAcumulable del nodo Nomina12:SeparacionIndemnizacion de ser mayor a igual a 0."

                End If

            Else
                _cValidacionFormula.EstadoId = "2"
                _cValidacionFormula.Estado = _rInvalido
                _cValidacionFormula.InfoResultado = "El atributo IngresoNoAcumulable del nodo Nomina12:SeparacionIndemnizacion es requerido."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _ingresoNoAcumulable = Nothing
        End Try

    End Sub

#End Region

#Region "Deducciones"

    Public Sub GPO4_Valida_Nomina12_Deducciones_TotalOtrasDeducciones(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalOtrasDeducciones As Decimal = 0
        Dim _sumOtrasDedducciones As Decimal = 0
        Dim nodoDeducciones As XmlNodeList

        Try
            With _cValidacionFormula
                .ReglaId = "436"
                .Nombre = "Validación del atributo TotalOtrasDeducciones del nodo Nomina12:Deducciones."
                .Descripcion = "Se puede registrar el total de las deducciones (descuentos) aplicables al trabajador, sin considerar la clave de tipo deducción ""002"" (ISR)."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el total de las deducciones (descuentos) aplicables al trabajador, sin considerar la clave de tipo deducción ""002"" (ISR)."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Deducciones", _nmsp_Nomina12).Attributes("TotalOtrasDeducciones") Is Nothing Then

                nodoDeducciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Deducciones/nomina12:Deduccion", vManager)

                For Each deduccion In nodoDeducciones

                    If deduccion.Attributes("TipoDeduccion").Value.Trim.ToString <> "002" Then
                        _sumOtrasDedducciones += deduccion.Attributes("Importe").Value.Trim
                    End If

                Next

                Try
                    _totalOtrasDeducciones = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Deducciones", _nmsp_Nomina12).Attributes("TotalOtrasDeducciones").Value.Trim()
                Catch ex As Exception
                End Try

                If _totalOtrasDeducciones = _sumOtrasDedducciones Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalOtrasDeducciones del nodo Nomina12:Deducciones es válido."
                ElseIf (_totalOtrasDeducciones - _sumOtrasDedducciones > -1) Or (_totalOtrasDeducciones - _sumOtrasDedducciones < 1) Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalOtrasDeducciones es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalOtrasDeducciones no es válido."
                End If
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo TotalOtrasDeducciones del nodo Nomina12:Deducciones es opcinal."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalOtrasDeducciones = Nothing
            _sumOtrasDedducciones = Nothing
            nodoDeducciones = Nothing
        End Try
    End Sub

    Public Sub GPO4_Valida_Nomina12_Deducciones_TotalImpuestosRetenidos(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalImpuestosRetenidos As Decimal = 0
        Dim _sumOtrasDedducciones As Decimal = 0
        Dim nodoDeducciones As XmlNodeList

        Try
            With _cValidacionFormula
                .ReglaId = "437"
                .Nombre = "Validación del atributo TotalImpuestosRetenidos del nodo Nomina12:Deducciones."
                .Descripcion = "Es la suma de impuestos sobre la renta retenido, es decir, donde la clave de tipo de deducción sea ""002"" (ISR)."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "En caso de no existir la clave tipo deducción ""002"" (ISR), no se deberá registrar ningún dato en este campo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Deducciones", _nmsp_Nomina12).Attributes("TotalImpuestosRetenidos") Is Nothing Then

                nodoDeducciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Deducciones/nomina12:Deduccion", vManager)

                For Each deduccion In nodoDeducciones

                    If deduccion.Attributes("TipoDeduccion").Value.Trim.ToString = "002" Then
                        _sumOtrasDedducciones += deduccion.Attributes("Importe").Value.Trim
                    End If

                Next

                Try
                    _totalImpuestosRetenidos = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Deducciones", _nmsp_Nomina12).Attributes("TotalImpuestosRetenidos").Value.Trim()
                Catch ex As Exception
                End Try

                If _totalImpuestosRetenidos = _sumOtrasDedducciones Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El atributo TotalImpuestosRetenidos del nodo Nomina12:Deducciones es válido."
                ElseIf (_totalImpuestosRetenidos - _sumOtrasDedducciones > -1) Or (_totalImpuestosRetenidos - _sumOtrasDedducciones < 1) Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalImpuestosRetenidos es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del TotalImpuestosRetenidos no es válido."
                End If
            Else
                _cValidacionFormula.EstadoId = "1"
                _cValidacionFormula.Estado = _rValido
                _cValidacionFormula.InfoResultado = "El atributo TotalImpuestosRetenidos del nodo Nomina12:Deducciones es opcinal."
            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _totalImpuestosRetenidos = Nothing
            _sumOtrasDedducciones = Nothing
            nodoDeducciones = Nothing
        End Try
    End Sub

    '///nodo deduccion
    Public Sub GPO4_Valida_Nomina12_Deducciones_TipoDeduccion(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _tipoDeduccion As String = ""
        Dim nodoDeducciones As XmlNodeList

        Try

            nodoDeducciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Deducciones/nomina12:Deduccion", vManager)

            For Each deduccion In nodoDeducciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "438"
                    .Nombre = "Validación del atributo TipoDeduccion del nodo Nomina12:Deduccciones."
                    .Descripcion = "Se debe registrar la clave agrupadora que clasifica cada una de las deducciones (descuentos) del trabajador."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Las diferentes claves de tipos de deducciones se encuentran incluidas en el catálogo c_TipoDeduccion publicado en el Portal del SAT."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not deduccion.Attributes("TipoDeduccion") Is Nothing Then

                    Try
                        _tipoDeduccion = deduccion.Attributes("TipoDeduccion").Value.Trim
                    Catch ex As Exception
                    End Try

                    If ObtieneTipoDeduccion(_tipoDeduccion) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo TipoDeduccion del nodo Nomina12:Deducciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El atributo TipoDeduccion no se encuentra incluida en el catálogo c_TipoDeduccion publicado en el Portal del SAT."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo TipoDeduccion del nodo Nomina12:Deducciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _tipoDeduccion = Nothing
            nodoDeducciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Deducciones_Clave(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _clave As String = ""
        Dim nodoDeducciones As XmlNodeList

        Try

            nodoDeducciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Deducciones/nomina12:Deduccion", vManager)

            For Each deduccion In nodoDeducciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "439"
                    .Nombre = "Validación del atributo Clave del nodo Nomina12:Deducciones."
                    .Descripcion = "Se debe registrar la clave de control interno que asigna el patrón a cada deducción (descuento) de nómina propia de su contabilidad."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Puede conformarse desde 3 hasta 15 caracteres."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not deduccion.Attributes("Clave") Is Nothing Then

                    Try
                        _clave = deduccion.Attributes("Clave").Value.Trim
                    Catch ex As Exception
                    End Try

                    If Valida_Clave(_clave) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo Clave del nodo Nomina12:Deducciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El valor del atributo Clave no se conforma de 3 a 15 caracteres. Verifique se se cumpla con las disposición establecida por el SAT"
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo Clave del nodo Nomina12:Deducciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _clave = Nothing
            nodoDeducciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Deducciones_Concepto(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _concepto As String = ""
        Dim _tipoDeduccion As String = ""
        Dim _conceptoDeduccion As String = ""
        Dim nodoDeducciones As XmlNodeList

        Try

            nodoDeducciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Deducciones/nomina12:Deduccion", vManager)

            For Each deduccion In nodoDeducciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "440"
                    .Nombre = "Validación del atributo Concepto del nodo Nomina12:Deducciones."
                    .Descripcion = "Se debe registrar la descripción de cada uno de los conceptos de deducción."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Se ingresa el nombre o descripción específica que dé el patrón de cada uno de los conceptos de deducción (descuentos) realizados al trabador que corresponda."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not deduccion.Attributes("Concepto") Is Nothing Then

                    Try
                        _concepto = deduccion.Attributes("Concepto").Value.Trim
                    Catch ex As Exception
                    End Try

                    Try
                        _tipoDeduccion = deduccion.Attributes("TipoDeduccion").Value.Trim
                    Catch ex As Exception
                    End Try

                    Try
                        _conceptoDeduccion = ObtieneTipoDeduccionPorConcepto(_tipoDeduccion)
                    Catch ex As Exception
                    End Try

                    If _conceptoDeduccion.ToUpper.Contains(_concepto.ToUpper) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo Concepto del nodo Nomina12:Deducciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "3"
                        _cValidacionFormula.Estado = _rAlerta
                        _cValidacionFormula.InfoResultado = "El valor del atributo Concepto debe tener relación y sea concordante con la descripción con el catálogo c_TipoDeduccion."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo Concepto del nodo Nomina12:Deducciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _concepto = Nothing
            _tipoDeduccion = Nothing
            _conceptoDeduccion = Nothing
            nodoDeducciones = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Deducciones_Importe(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _importe As Decimal = 0
        Dim nodoDeducciones As XmlNodeList

        Try

            nodoDeducciones = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Deducciones/nomina12:Deduccion", vManager)

            For Each deduccion In nodoDeducciones
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "441"
                    .Nombre = "Validación del atributo Importe del nodo Nomina12:Deducciones."
                    .Descripcion = "Se debe registrar el importe de un concepto de deducción (descuento) y debe ser mayor que cero."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Se debe registrar el importe de un concepto de deducción (descuento) y debe ser mayor que cero."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not deduccion.Attributes("Importe") Is Nothing Then

                    Try
                        _importe = deduccion.Attributes("Importe").Value.Trim
                    Catch ex As Exception
                    End Try

                    If _importe > 0 Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo Importe del nodo Nomina12:Deducciones es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El valor Importe debe ser mayor a 0."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo Importe del nodo Nomina12:Deducciones es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _importe = Nothing
            nodoDeducciones = Nothing
        End Try

    End Sub

#End Region

#Region "OtrosPagos"



#End Region

#Region "Incapacidades"

    Public Sub GPO4_Valida_Nomina12_Incapacidades_DiasIncapacidad(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _diasIncapacidad As Int16 = 0
        Dim nodoIncapacidades As XmlNodeList

        Try

            nodoIncapacidades = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Incapacidades/nomina12:Incapacidad", vManager)

            For Each incapacidad In nodoIncapacidades
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "450"
                    .Nombre = "Validación del atributo DiasIncapacidad del nodo Nomina12:Incapacidades."
                    .Descripcion = "Se debe registrar el número de días enteros que el trabajador se incapacitó en el periodo."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Se debe registrar el número de días enteros que el trabajador se incapacitó en el periodo."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not incapacidad.Attributes("DiasIncapacidad") Is Nothing Then

                    Try
                        _diasIncapacidad = incapacidad.Attributes("DiasIncapacidad").Value.Trim
                    Catch ex As Exception
                    End Try

                    If _diasIncapacidad >= 1 Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo DiasIncapacidad del nodo Nomina12:Incapacidades es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El valor DiasIncapacidad debe ser mayor a 1."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo DiasIncapacidad del nodo Nomina12:Incapacidades es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _diasIncapacidad = Nothing
            nodoIncapacidades = Nothing
        End Try

    End Sub

    Public Sub GPO4_Valida_Nomina12_Incapacidades_TipoIncapacidad(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _tipoIncapacidad As String = ""
        Dim nodoIncapacidades As XmlNodeList

        Try

            nodoIncapacidades = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Incapacidades/nomina12:Incapacidad", vManager)

            For Each incapacidad In nodoIncapacidades
                _cValidacionFormula = New ValidacionClass

                With _cValidacionFormula
                    .ReglaId = "451"
                    .Nombre = "Validación del atributo TipoIncapacidad del nodo Nomina12:Incapacidades."
                    .Descripcion = "Se debe registrar la clave del tipo de incapacidad que le fue otorgada al trabajador."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Las diferentes claves de tipos de incapacidad se encuentran incluidas en el catálogo c_TipoIncapacidad publicado en el Portal del SAT."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not incapacidad.Attributes("TipoIncapacidad") Is Nothing Then

                    Try
                        _tipoIncapacidad = incapacidad.Attributes("TipoIncapacidad").Value.Trim
                    Catch ex As Exception
                    End Try

                    If ObtieneTipoIncapacidad(_tipoIncapacidad) Then
                        _cValidacionFormula.EstadoId = "1"
                        _cValidacionFormula.Estado = _rValido
                        _cValidacionFormula.InfoResultado = "El atributo TipoIncapacidad del nodo Nomina12:Incapacidades es válido."
                    Else
                        _cValidacionFormula.EstadoId = "2"
                        _cValidacionFormula.Estado = _rInvalido
                        _cValidacionFormula.InfoResultado = "El valor del atributo TipoIncapacidad no se encuentra incluida en el catálogo c_TipoIncapacidad publicado en el Portal del SAT."
                    End If

                Else
                    _cValidacionFormula.EstadoId = "2"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El atributo TipoIncapacidad del nodo Nomina12:Incapacidades es requerido."
                End If

            Next

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "2"
            _cValidacionFormula.Estado = _rInvalido
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        Finally
            _tipoIncapacidad = Nothing
            nodoIncapacidades = Nothing
        End Try

    End Sub

#End Region

#End Region

End Class
