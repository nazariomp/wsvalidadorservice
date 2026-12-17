Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales
Imports System.Xml

Class GrupoFormulas

    Private _nmsp_locales As String = "http://www.sat.gob.mx/implocal"
    Private _nmsp_Nomina As String = "http://www.sat.gob.mx/nomina"

    Public Sub GeneraGrupoFormulas(ByRef _cGrupoFormulas As GrupoClass)
        Try
            With _cGrupoFormulas
                .GrupoId = "4"
                .Nombre = "GRUPO DE VALIDACION DE FORMULAS Y ARITMETICA"
                .Descripcion = "Contiene las validaciones que se realizan sobre los importes y cantidades del comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .NoAlertas = "0"
                .NoInvalidos = "0"
                .NoValidaciones = "0"
                .NoValidos = "0"
                ._ErrorDesc = "False"
            End With
        Catch ex As Exception
            ' Se ignora
        End Try
    End Sub

    Public Sub GPO4_ValidaSubtotal(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim decSubtotal As Decimal = 0.0
        Dim _subTotal As Decimal = 0.0
        Dim decIEPS As Decimal = 0.0
        Dim decSubtotalAlterno As Decimal = 0.0
        Dim blnNomina As Boolean = False
        Dim decSubtotalNomina As Decimal = 0.0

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

            ''Se busca si existe el Nodo de Nomina
            Try
                If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina) Is Nothing Then
                    blnNomina = True
                Else
                    blnNomina = False
                End If
            Catch ex As Exception
                blnNomina = False
            End Try


            For Each _nodo As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Conceptos", _nmsp).ChildNodes
                If _nodo.NodeType = XmlNodeType.DocumentFragment OrElse _nodo.NodeType = XmlNodeType.Element Then
                    decSubtotal += _nodo.Attributes("importe").Value
                    decSubtotalNomina = _nodo.Attributes("importe").Value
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


            If blnNomina = False Then

                ''TODOS LOS COMPROBANTES EXCEPTO NOMINA
                decSubtotalAlterno = decSubtotal + decIEPS

                If decSubtotal = _subTotal Then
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

            Else

                ''NOMINA
                If decSubtotalNomina = _subTotal Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El cálculo del subtotal es válido."
                ElseIf (_subTotal - decSubtotalNomina) > -1 AndAlso (_subTotal - decSubtotalNomina) < 1 Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del subtotal es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del subtotal no coincide."
                End If

            End If


        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        End Try
    End Sub

    Public Sub GPO4_ValidaTotal(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim decTotal As Decimal = 0.0
        Dim decSubtotal As Decimal = 0.0
        Dim decDescuentos As Decimal = 0.0
        Dim decTraslados As Decimal = 0.0
        Dim decRetenciones As Decimal = 0.0
        Dim _total As Decimal = 0.0
        Dim decTotalGasolinero As Decimal = 0.0
        Dim decIEPS As Decimal = 0.0
        Dim blnNomina As Boolean = False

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
            Try
                If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina) Is Nothing Then
                    blnNomina = True
                Else
                    blnNomina = False
                End If
            Catch ex As Exception
                blnNomina = False
            End Try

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

            If blnNomina = False Then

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
                    _cValidacionFormula.InfoResultado = "El cálculo del total no coincide, esto puede deberse a que no se reflejan los impuestos."
                Else
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "El cálculo del total no es válido."
                End If

            Else
                ''EXCLUSIVO NOMINA
                decTotal = ((decSubtotal - decDescuentos) - decRetenciones)

                If decTotal = _total Then
                    _cValidacionFormula.EstadoId = "1"
                    _cValidacionFormula.Estado = _rValido
                    _cValidacionFormula.InfoResultado = "El cálculo del total es válido."
                ElseIf (_total - decTotal) > -1 AndAlso (_total - decTotal) < 1 Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del total es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "El cálculo del total no es válido."
                End If

            End If

        Catch ex As Exception
            _cValidacionFormula.EstadoId = "3"
            _cValidacionFormula.Estado = _rAlerta
            _cValidacionFormula.InfoResultado = _strErrorDefault
            _cValidacionFormula.InfoTecnica = ex.ToString
            _cValidacionFormula.ErrorDesc = "True"
        End Try
    End Sub

    Public Sub GPO4_ValidaImporteEnConcepto(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)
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
                ElseIf (_importe - decImporte) >= -0.5 AndAlso (_importe - decImporte) < 1 Then
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rAlerta
                    _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("descripcion").Value) & " el cálculo del importe es válido, aunque contiene redondeo."
                Else
                    _cValidacionFormula.EstadoId = "3"
                    _cValidacionFormula.Estado = _rInvalido
                    _cValidacionFormula.InfoResultado = "Para el concepto " & ReplaceChars(_concepto.Attributes("descripcion").Value) & " el cálculo del importe no es válido."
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
        End Try
    End Sub

    Public Sub GPO4_ValidaTotalImpuestosTrasladados(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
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
                        decTraslados += _traslado.Attributes("importe").Value
                    End If
                Next
            Catch ex As Exception
                decTraslados = 0.0
            End Try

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
        End Try
    End Sub

    Public Sub GPO4_ValidaTotalImpuestosRetenidos(ByRef _cValidacionFormula As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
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
                        decRetenidos += _retenido.Attributes("importe").Value
                    End If
                Next
            Catch ex As Exception
                decRetenidos = 0.0
            End Try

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
        End Try
    End Sub

End Class
