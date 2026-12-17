Imports System.Xml
Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales

Class GrupoContenido

    Private _nmsp_Nomina As String = "http://www.sat.gob.mx/nomina"
    Private _nmsp_Nomina12 As String = "http://www.sat.gob.mx/nomina12"
    Private _nmsp_Pagos As String = "http://www.sat.gob.mx/Pagos"
    Private _nmsp_Pagos20 As String = "http://www.sat.gob.mx/Pagos20"

    Public Sub GeneraGrupoContenido(ByRef _cGrupoSAT As GrupoClass)
        Try
            With _cGrupoSAT
                .GrupoId = "3"
                .Nombre = "GRUPO DE VALIDACION DE CONTENIDO"
                .Descripcion = "Abarca las validaciones que se realizan sobre el contenido del comprobante."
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

    Public Sub GPO3_ValidaModificacionDeCaracteres(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Try

            With _cValidacionContenido
                .ReglaId = "301"
                .Nombre = "Validación de Modificación de caracteres"
                .Descripcion = "Valida que los caracteres no hayan sido modificados o cambiados al ser enviados por un medio de correo electrónico."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Los caracteres se deben encontrar dentro de los caracteres permitidos según el Encoding UTF-8 y deberán ser los mismos que se incluyeron originalmente para sellar el comprobante."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With


            If _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã¡") > 0 OrElse _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã©") > 0 OrElse _
            _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã*") > 0 OrElse _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã³") > 0 OrElse _
            _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ãº") > 0 OrElse _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã") > 0 OrElse _
            _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã" & Chr(147)) > 0 OrElse _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ãš") > 0 OrElse _
            _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã±") > 0 OrElse _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Ã'") > 0 OrElse _
            _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Âº") > 0 OrElse _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Âª") > 0 OrElse _
            _xmlDoc("Comprobante", _nmsp).InnerXml.IndexOf("Â¿") > 0 Then
                _cValidacionContenido.InfoResultado = "Se detectó que el contenido del comprobante pudo ser modificado por un cliente de correo electrónico durante su envío. Favor de verificar modificaciones en caracteres especiales y caracteres con acento."
                _cValidacionContenido.Estado = _rAlerta
                _cValidacionContenido.EstadoId = "3"
            Else
                _cValidacionContenido.InfoResultado = "El contenido del comprobante no ha sido modificado."
                _cValidacionContenido.Estado = _rValido
                _cValidacionContenido.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        End Try
    End Sub

    Public Sub GPO3_ValidaEspaciosEnBlanco(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)
        ValidaEspaciosEnNodo(_xmlDoc("Comprobante", _nmsp), _nodo, _mostrarSoloInvalidos, _xmlResultado)
    End Sub

    Private Sub ValidaEspaciosEnNodo(ByVal _elemento As XmlElement, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)
        Dim _cValidacionContenido As ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        Try
            If Not _elemento Is Nothing Then
                For Each elem As XmlNode In _elemento.ChildNodes
                    If elem.NodeType = XmlNodeType.Element Then
                        ValidaEspaciosEnNodo(elem, _nodo, _mostrarSoloInvalidos, _xmlResultado)
                    End If
                Next

                For Each atributo As XmlAttribute In _elemento.Attributes
                    _cValidacionContenido = New ValidacionClass
                    With _cValidacionContenido
                        .ReglaId = "302"
                        .Nombre = "Validación de Espacios en Blanco y caracteres inválidos"
                        .Descripcion = "Valida que los atributos no contengan espacios en blanco al principio o al final, de la misma manera se valida que no contenga caracteres no permitidos."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Valida que los atributos no contengan espacios en blanco al principio o al final, de la misma manera se valida que no contenga caracteres no permitidos."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Len(atributo.Value) <> Len(LTrim(atributo.Value)) Then
                        _cValidacionContenido.InfoResultado = "Se encontró un espacio en blanco al inicio del atributo " & atributo.Name & "."
                        _cValidacionContenido.Estado = _rAlerta
                        _cValidacionContenido.EstadoId = "3"
                    ElseIf Len(atributo.Value) <> Len(RTrim(atributo.Value)) Then
                        _cValidacionContenido.InfoResultado = "Se encontró un espacio en blanco al final del atributo " & atributo.Name & "."
                        _cValidacionContenido.Estado = _rAlerta
                        _cValidacionContenido.EstadoId = "3"
                    Else
                        _cValidacionContenido.InfoResultado = "El contenido del atributo " & atributo.Name & " es válido."
                        _cValidacionContenido.Estado = _rValido
                        _cValidacionContenido.EstadoId = "1"
                    End If

                    AgregaValidacionAPadre(_mostrarSoloInvalidos, _cValidacionContenido, _xmlResultado, nodoValidacion, _nodo)
                    ContabilizaValidacionGrupo(_nodo.ChildNodes(0), _cValidacionContenido.EstadoId)
                Next
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _cValidacionContenido = Nothing
            nodoValidacion = Nothing
        End Try
    End Sub

    Public Sub GPO3_ValidaBanco(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

        Dim blnNomina As Boolean = False, _
            strClave As String = "", _
            _cValidacionContenido As ValidacionClass, _
            nodoValidacion As XmlDocumentFragment

        Try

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

            ''Se establece el valor a buscar
            Try
                strClave = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Attributes("Banco").Value.ToString.Trim
            Catch ex As Exception
                strClave = ""
            End Try

            If blnNomina = True And strClave <> "" Then

                _cValidacionContenido = New ValidacionClass
                With _cValidacionContenido
                    .ReglaId = "303"
                    .Nombre = "Validación de la clave del Banco."
                    .Descripcion = "Valida la clave del Banco conforme al catálogo, donde se realiza un depósito de nómina."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Valida la clave del Banco conforme al catálogo, donde se realiza un depósito de nómina."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not ObtieneBanco(strClave) Then
                    _cValidacionContenido.InfoResultado = "No se encontró la clave del Banco por el cual se tiene contratado al trabajador."
                    _cValidacionContenido.Estado = _rAlerta
                    _cValidacionContenido.EstadoId = "3"
                Else
                    _cValidacionContenido.InfoResultado = "El contenido del atributo Banco es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                End If

                AgregaValidacionAPadre(_mostrarSoloInvalidos, _cValidacionContenido, _xmlResultado, nodoValidacion, _nodo)
                ContabilizaValidacionGrupo(_nodo.ChildNodes(0), _cValidacionContenido.EstadoId)

            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            blnNomina = Nothing
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO3_ValidaTipoPercepcion(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

        Dim strResultado As String = "", _
            blnPagos As Boolean = False, _
            strClave As String = "", _
            _cValidacionContenido As ValidacionClass, _
            nodoValidacion As XmlDocumentFragment

        Try

            ''Se busca si existe el Nodo de Nomina Percepciones
            Try
                If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("pago10:Pagos", _nmsp_Pagos) Is Nothing Then
                    blnPagos = True
                Else
                    blnPagos = False
                End If
            Catch ex As Exception
                blnPagos = False
            End Try


            If blnPagos = True Then

                For Each _concepto As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("pago10:Pagos", _nmsp_Nomina).ChildNodes

                    _cValidacionContenido = New ValidacionClass
                    With _cValidacionContenido
                        .ReglaId = "305"
                        .Nombre = "Validación de clave de la Forma De PagoP."
                        .Descripcion = "Valida la clave agrupadora. Clasifica la Forma De Pago conforme al catálogo publicado en el portal del SAT en internet."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Valida la clave agrupadora. Clasifica la Forma De Pago conforme al catálogo publicado en el portal del SAT en internet."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    Try
                        strClave = _concepto.Attributes("FormaDePagoP").Value.ToString.Trim
                    Catch ex As Exception
                        strClave = ""
                    End Try

                    'strResultado = ObtieneTipoPercepcion(strClave)
                    strResultado = ObtieneFormaPago(strClave)

                    If strResultado = "" Then
                        _cValidacionContenido.InfoResultado = String.Format("No se encontró la clave {0} de Tipo FormaPago.", strClave)
                        _cValidacionContenido.Estado = _rAlerta
                        _cValidacionContenido.EstadoId = "3"
                    Else
                        _cValidacionContenido.InfoResultado = "El contenido del atributo FormaDePagoP es válido."
                        _cValidacionContenido.Estado = _rValido
                        _cValidacionContenido.EstadoId = "1"
                    End If

                    AgregaValidacionAPadre(_mostrarSoloInvalidos, _cValidacionContenido, _xmlResultado, nodoValidacion, _nodo)
                    ContabilizaValidacionGrupo(_nodo.ChildNodes(0), _cValidacionContenido.EstadoId)
                Next

            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            blnPagos = Nothing
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO3_ValidaTipoDeduccion(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

        Dim strResultado As String = "", _
            blnNomina As Boolean = False, _
            strClave As String = "", _
            _cValidacionContenido As ValidacionClass, _
            nodoValidacion As XmlDocumentFragment

        Try

            ''Se busca si existe el Nodo de Nomina Deduccion
            Try
                If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Deducciones", _nmsp_Nomina) Is Nothing Then
                    blnNomina = True
                Else
                    blnNomina = False
                End If
            Catch ex As Exception
                blnNomina = False
            End Try


            If blnNomina = True Then

                For Each _concepto As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Deducciones", _nmsp_Nomina).ChildNodes

                    _cValidacionContenido = New ValidacionClass
                    With _cValidacionContenido
                        .ReglaId = "306"
                        .Nombre = "Validación de clave de la deducción."
                        .Descripcion = "Valida la clave agrupadora. Clasifica la deducción conforme al catálogo publicado en el portal del SAT en internet."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Valida la clave agrupadora. Clasifica la deducción conforme al catálogo publicado en el portal del SAT en internet."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    Try
                        strClave = _concepto.Attributes("TipoDeduccion").Value.ToString.Trim
                    Catch ex As Exception
                        strClave = ""
                    End Try

                    strResultado = ObtieneTipoDeduccion(strClave)

                    If strResultado = "" Then
                        _cValidacionContenido.InfoResultado = String.Format("No se encontró la clave {0} de Tipo Deducción.", strClave)
                        _cValidacionContenido.Estado = _rAlerta
                        _cValidacionContenido.EstadoId = "3"
                    Else
                        _cValidacionContenido.InfoResultado = "El contenido del atributo TipoDeduccion es válido."
                        _cValidacionContenido.Estado = _rValido
                        _cValidacionContenido.EstadoId = "1"
                    End If

                    AgregaValidacionAPadre(_mostrarSoloInvalidos, _cValidacionContenido, _xmlResultado, nodoValidacion, _nodo)
                    ContabilizaValidacionGrupo(_nodo.ChildNodes(0), _cValidacionContenido.EstadoId)
                Next

            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            blnNomina = Nothing
            strClave = Nothing
        End Try
    End Sub

    'Public Sub GPO3_ValidaTipoIncapacidad(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

    '    Dim strResultado As String = "", _
    '        blnNomina As Boolean = False, _
    '        strClave As String = "", _
    '        _cValidacionContenido As ValidacionClass, _
    '        nodoValidacion As XmlDocumentFragment

    '    Try

    '        ''Se busca si existe el Nodo de Nomina Incapacidad
    '        Try
    '            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Incapacidades", _nmsp_Nomina) Is Nothing Then
    '                blnNomina = True
    '            Else
    '                blnNomina = False
    '            End If
    '        Catch ex As Exception
    '            blnNomina = False
    '        End Try


    '        If blnNomina = True Then

    '            For Each _concepto As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Incapacidades", _nmsp_Nomina).ChildNodes

    '                _cValidacionContenido = New ValidacionClass
    '                With _cValidacionContenido
    '                    .ReglaId = "307"
    '                    .Nombre = "Validación de clave de la razón de la incapacidad."
    '                    .Descripcion = "Valida la razón de la incapacidad, Catálogo publicado en el portal del SAT en internet."
    '                    .BaseFundamento = _FundamentoDefault
    '                    .Fundamento = "Valida la razón de la incapacidad, Catálogo publicado en el portal del SAT en internet."
    '                    .Estado = "Sin Validar"
    '                    .EstadoId = "0"
    '                    .InfoTecnica = ""
    '                    .InfoResultado = ""
    '                    .ErrorDesc = "False"
    '                End With

    '                ''Se establece el valor a buscar
    '                Try
    '                    strClave = CInt(_concepto.Attributes("TipoIncapacidad").Value.ToString.Trim)
    '                Catch ex As Exception
    '                    strClave = ""
    '                End Try

    '                If strClave <> "" Then
    '                    strResultado = ObtieneTipoIncapacidad(strClave)
    '                Else
    '                    strResultado = ""
    '                End If

    '                If strResultado = "" Then
    '                    _cValidacionContenido.InfoResultado = String.Format("No se encontró la clave {0} de Tipo Incapacidad.", strClave)
    '                    _cValidacionContenido.Estado = _rAlerta
    '                    _cValidacionContenido.EstadoId = "3"
    '                Else
    '                    _cValidacionContenido.InfoResultado = "El contenido del atributo TipoIncapacidad es válido."
    '                    _cValidacionContenido.Estado = _rValido
    '                    _cValidacionContenido.EstadoId = "1"
    '                End If

    '                AgregaValidacionAPadre(_mostrarSoloInvalidos, _cValidacionContenido, _xmlResultado, nodoValidacion, _nodo)
    '                ContabilizaValidacionGrupo(_nodo.ChildNodes(0), _cValidacionContenido.EstadoId)
    '            Next

    '        End If

    '    Catch ex As Exception
    '        _cValidacionContenido.EstadoId = "3"
    '        _cValidacionContenido.Estado = _rAlerta
    '        _cValidacionContenido.InfoResultado = _strErrorDefault
    '        _cValidacionContenido.InfoTecnica = ex.ToString
    '        _cValidacionContenido.ErrorDesc = "True"
    '    Finally
    '        strResultado = Nothing
    '        blnNomina = Nothing
    '        strClave = Nothing
    '    End Try
    'End Sub

#Region "Recibo de Pagos"

    Public Sub GPO3_ValidaFormaDePagoP(ByRef cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal ns_cfd As String, ByVal nmsp_Pagos As String, ByVal _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = _xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pagos As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "308"
                        .Nombre = "Validación de clave de la FormaDePagoP."
                        .Descripcion = "Valida la clave agrupadora. Clasifica la FormaDePagoP conforme al catálogo publicado en el portal del SAT en internet."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Valida la clave agrupadora. Clasifica la FormaDePagoP conforme al catálogo publicado en el portal del SAT en internet."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    'If Not pagos.Attributes("FormaDePagoP") Is Nothing Then
                    '    Dim strFormaDePagoP As String = ObtieneFormaPago(pagos.Attributes("FormaDePagoP").Value.Trim)

                    '    If strFormaDePagoP = "" Then
                    '        cValidacion.InfoResultado = String.Format("No se encontró la clave {0} de FormaDePagoP en el catálogo del SAT.", strFormaDePagoP)
                    '        cValidacion.Estado = _rInvalido
                    '        cValidacion.EstadoId = "2"
                    '    Else
                    '        cValidacion.InfoResultado = "El contenido del atributo FormaDePagoP es válido."
                    '        cValidacion.Estado = _rValido
                    '        cValidacion.EstadoId = "1"
                    '    End If
                    'Else
                    '    cValidacion.InfoResultado = "El atributo FormaDePagoP es requerido."
                    '    cValidacion.Estado = _rInvalido
                    '    cValidacion.EstadoId = "2"
                    'End If

                    If pagos.Attributes("FormaDePagoP") Is Nothing Then
                        cValidacion.InfoResultado = "El atributo FormaDePagoP es requerido."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    Else
                        Dim strClave As String = Nothing
                        Dim strResultado As String = Nothing

                        Try
                            strClave = pagos.Attributes("FormaDePagoP").Value.Trim
                        Catch ex As Exception
                            strClave = ""
                        End Try

                        If strClave <> "" Then
                            strResultado = ObtieneFormaPago(strClave)
                        Else
                            strResultado = ""
                        End If

                        If strResultado = "" Then
                            cValidacion.InfoResultado = "El contenido del atributo FormaDePagoP es inválido; no se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo FormaDePagoP es válido y se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        End If
                    End If
                Next
            ElseIf _version = 3.3 Then
                pagosList = _xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                With cValidacion
                    .ReglaId = "308"
                    .Nombre = "Validación de clave de la FormaDePagoP."
                    .Descripcion = "Valida la clave agrupadora. Clasifica la FormaDePagoP conforme al catálogo publicado en el portal del SAT en internet."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Valida la clave agrupadora. Clasifica la FormaDePagoP conforme al catálogo publicado en el portal del SAT en internet."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                For Each pagos As XmlElement In pagosList
                    If pagos.Attributes("FormaDePagoP") Is Nothing Then
                        cValidacion.InfoResultado = "El atributo FormaDePagoP es requerido."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    Else
                        Dim strClave As String = Nothing
                        Dim strResultado As String = Nothing

                        Try
                            strClave = pagos.Attributes("FormaDePagoP").Value.Trim
                        Catch ex As Exception
                            strClave = ""
                        End Try

                        If strClave <> "" Then
                            strResultado = ObtieneFormaPago(strClave)
                        Else
                            strResultado = ""
                        End If

                        If strResultado = "" Then
                            cValidacion.InfoResultado = "El contenido del atributo FormaDePagoP es inválido; no se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo FormaDePagoP es válido y se encuentra en el catálogo del SAT."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        End If
                    End If
                Next
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub

    Public Sub GPO3_ValidaMonedaP(ByRef cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal ns_cfd As String, ByVal nmsp_Pagos As String, ByVal _version As Decimal, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = _xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pagos As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "309"
                        .Nombre = "Validación de clave de la MonedaP."
                        .Descripcion = "Valida la clave agrupadora. Clasifica la MonedaP conforme al catálogo publicado en el portal del SAT en internet."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Valida la clave agrupadora. Clasifica la MonedaP conforme al catálogo publicado en el portal del SAT en internet."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not pagos.Attributes("MonedaP") Is Nothing Then
                        Dim strMonedaP As String = ObtieneMoneda(pagos.Attributes("MonedaP").Value.Trim)

                        If strMonedaP = "" Or strMonedaP = "XXX" Then
                            cValidacion.InfoResultado = String.Format("No se encontró la clave {0} de MonedaP en el catálogo del SAT.", strMonedaP)
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo MonedaP es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo MonedaP debe tener un valor."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Next
            ElseIf _version = 3.3 Then
                pagosList = _xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)
                With cValidacion
                    .ReglaId = "309"
                    .Nombre = "Validación de clave de la MonedaP."
                    .Descripcion = "Valida la clave agrupadora. Clasifica la MonedaP conforme al catálogo publicado en el portal del SAT en internet."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Valida la clave agrupadora. Clasifica la MonedaP conforme al catálogo publicado en el portal del SAT en internet."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                For Each pagos As XmlElement In pagosList
                    If Not pagos.Attributes("MonedaP") Is Nothing Then
                        Dim strMonedaP As String = ObtieneMoneda(pagos.Attributes("MonedaP").Value.Trim)

                        If strMonedaP = "" Or strMonedaP = "XXX" Then
                            cValidacion.InfoResultado = String.Format("No se encontró la clave {0} de MonedaP en el catálogo del SAT.", strMonedaP)
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo MonedaP es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo MonedaP debe tener un valor."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Next
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub

    Public Sub GPO3_ValidaTipoCambioP(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal ns_cfd As String, ByVal nmsp_Pagos As String, ByRef version As String, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)

        Dim strResultado As String = "", _
            strClave As String = "", _
            strTipoCambio As String = "", _
            strMoneda As String = ""
        Dim varConceptos As XmlNodeList

        Try
            With _cValidacionContenido
                .ReglaId = "310"
                .Nombre = "Validación de clave de TipoCambioP."
                .Descripcion = "Valida la clave agrupadora. Clasifica TipoCambioP conforme al catálogo publicado en el portal del SAT en internet."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave agrupadora. Clasifica TipoCambioP conforme al catálogo publicado en el portal del SAT en internet."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            varConceptos = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/pago10:Pagos/pago10:Pago", vManager)

            For Each _concepto In varConceptos

                ''Se establece el valor a buscar
                Try
                    strTipoCambio = _concepto.Attributes("TipoCambioP").Value.ToString.Trim
                Catch ex As Exception
                    strTipoCambio = ""
                End Try

                Try
                    strMoneda = _concepto.Attributes("MonedaP").Value.ToString.Trim
                Catch ex As Exception
                    strMoneda = ""
                End Try

                ''Se establece el valor a buscar
                'If strMonto <> "MXN" Then
                '    Try
                '        strClave = _concepto.Attributes("Monto").Value.ToString.Trim
                '    Catch ex As Exception
                '        strClave = ""
                '    End Try
                'End If

                'If strClave <> "" Then
                '    strResultado = ObtieneMoneda(strClave)
                'Else
                '    strResultado = ""
                'End If

                If strMoneda <> "MXN" Then

                End If

                If strTipoCambio = 1 Then
                    _cValidacionContenido.InfoResultado = "El TipoCambioP del atributo Monto es Inválido."
                    _cValidacionContenido.Estado = _rInvalido
                    _cValidacionContenido.EstadoId = "2"
                Else
                    _cValidacionContenido.InfoResultado = "El TipoCambioP del atributo Monto es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                End If

            Next

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            varConceptos = Nothing
            strClave = Nothing
            strTipoCambio = Nothing
            strMoneda = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaFechaPago(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, ByVal _version As Decimal, vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            With cValidacion
                .ReglaId = "311"
                .Nombre = "Validacion del atributo FechaPago exista."
                .Descripcion = "Se debe registrar la fecha y hora en la que el beneficiario recibe el pago."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se expresa en la forma aaaa-mm-ddThh:mm:ss, de acuerdo con la especificación ISO 8601"
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With


            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pagos As XmlElement In pagosList
                    If Not pagos.Attributes("FechaPago") Is Nothing Then
                        cValidacion.InfoResultado = "El contenido del atributo FechaPago es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El atributo FechaPago es inválida, debe existir."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Next
            ElseIf _version = 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pagos As XmlElement In pagosList
                    If Not pagos.Attributes("FechaPago") Is Nothing Then
                        cValidacion.InfoResultado = "El contenido del atributo FechaPago es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El atributo FechaPago es inválida, debe existir."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Next
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosMonto(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            With cValidacion
                .ReglaId = "312"
                .Nombre = "Validacion del atributo Monto sea mayor a cero."
                .Descripcion = "Se debe registar el importe del Pago, este debe ser mayo a cero 0."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "La suma de los valores registrados en el nodo DoctoRelacionado, campo ImpPagado, debe ser menor o igual que el valor de este campo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                Dim montoTotalPagos As Decimal = 0
                Dim sumaMonto As Decimal = 0

                If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Totales", nmsp_Pagos).Attributes("MontoTotalPagos") Is Nothing Then
                    montoTotalPagos = Convert.ToDecimal(xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Totales", nmsp_Pagos).Attributes("MontoTotalPagos").Value)
                End If

                For Each pagos As XmlElement In pagosList
                    Dim monto As Decimal = Convert.ToDecimal(pagos.Attributes("Monto").Value)
                    Dim cambio As Decimal = 1
                    If Not pagos.Attributes("TipoCambioP") Is Nothing Then
                        cambio = Convert.ToDecimal(pagos.Attributes("TipoCambioP").Value)
                    End If

                    sumaMonto += monto * cambio
                Next

                If sumaMonto > 0 Then
                    If Math.Round(sumaMonto, 2, MidpointRounding.AwayFromZero) = montoTotalPagos Then
                        cValidacion.InfoResultado = "El contenido del atributo Monto es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El valor de este atributo debe ser igual al redondeo de la suma del resultado de multiplicar cada uno de los atributos Monto por el valor registrado en el atributo TipoCambioP de cada nodo Pago."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Else
                    cValidacion.InfoResultado = "El Monto es inválido, ImpPagado debe ser mayor a 0. La suma de los valores registrados en el nodo DoctoRelacionado, campo ImpPagado, debe ser menor o igual que el valor de Monto."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            ElseIf _version = 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    Dim montoPago As Decimal = 0

                    montoPago = pago.Attributes("Monto").Value

                    If montoPago > 0 Then
                        cValidacion.InfoResultado = "El contenido del atributo Monto es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    Else
                        cValidacion.InfoResultado = "El Monto es inválido, ImpPagado debe ser mayor a 0. La suma de los valores registrados en el nodo DoctoRelacionado, campo ImpPagado, debe ser menor o igual que el valor de Monto."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    End If
                Next
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosNumOperacion(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "313"
                        .Nombre = "Validacion del atributo NumOperacion sea mayor a 0 y menor a 100 caracteres."
                        .Descripcion = "Atributo condicional para expresar el número de cheque, número de autorización, número de referencia, clave de rastreo en caso de ser SPEI, línea de captura o algún número de referencia análogo que identifique la operación que ampara el pago efectuado."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Puede conformarse desde 1 hasta 100 caracteres."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not pago.Attributes("NumOperacion") Is Nothing Then
                        Dim strNumOperacion As String = Nothing

                        Try
                            strNumOperacion = pago.Attributes("NumOperacion").Value.Trim
                        Catch ex As Exception
                            strNumOperacion = ""
                        End Try

                        If strNumOperacion <> "" And strNumOperacion.Length <= 100 Then
                            cValidacion.InfoResultado = "El contenido del atributo NumOperacion es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        Else
                            cValidacion.InfoResultado = "El NumOperacion es inválida, NumOperacion debe ser mayor a 0. Registro un valor vacio."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El contenido del atributo NumOperacion es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    End If
                Next
            ElseIf _version = 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    If Not pago.Attributes("NumOperacion") Is Nothing Then
                        Dim strNumOperacion As String = Nothing

                        Try
                            strNumOperacion = pago.Attributes("NumOperacion").Value.Trim
                        Catch ex As Exception
                            strNumOperacion = ""
                        End Try

                        If strNumOperacion <> "" And strNumOperacion.Length <= 100 Then
                            cValidacion.InfoResultado = "El contenido del atributo NumOperacion es válido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        Else
                            cValidacion.InfoResultado = "El NumOperacion es inválida, NumOperacion debe ser mayor a 0. Registro un valor vacio."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Else
                        cValidacion.InfoResultado = "El contenido del atributo NumOperacion es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    End If
                Next
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosRfcEmisorCtaOrd(cValidacion As ValidacionClass, _xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim strRFC As String
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = _xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "314"
                        .Nombre = "Validacion del atributo RfcEmisorCtaOrd."
                        .Descripcion = "Se puede registrar la clave del RFC de la entidad emisora de la cueta de origen."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "La clave en el RFC que se registre debe estar en la lista de claves en el RFC inscritas en el SAT."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not pago.Attributes("RfcEmisorCtaOrd") Is Nothing Then
                        Try
                            strRFC = pago.Attributes("RfcEmisorCtaOrd").Value.Trim
                        Catch ex As Exception
                            strRFC = ""
                        End Try

                        If strRFC = "" Then
                            cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd no es válido. El atributo se encuentra vacio."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        Else
                            If ValidaRFC(strRFC) Then
                                cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd " & strRFC & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd " & strRFC & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd es válido."
                        cValidacion.EstadoId = "1"
                        cValidacion.Estado = _rValido
                    End If
                Next
            ElseIf _version = 3.3 Then
                With cValidacion
                    .ReglaId = "314"
                    .Nombre = "Validacion del atributo RfcEmisorCtaOrd."
                    .Descripcion = "Se puede registrar la clave del RFC de la entidad emisora de la cueta de origen."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "La clave en el RFC que se registre debe estar en la lista de claves en el RFC inscritas en el SAT."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not _xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("RfcEmisorCtaOrd") Is Nothing Then

                    Try
                        strRFC = _xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("RfcEmisorCtaOrd").Value.ToString.Trim
                    Catch ex As Exception
                        strRFC = ""
                    End Try

                    If strRFC = "" Then
                        cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd no es válido. El atributo se encuentra vacio."
                        cValidacion.EstadoId = "2"
                        cValidacion.Estado = _rInvalido
                    Else
                        If ValidaRFC(strRFC) Then
                            cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd " & strRFC & " es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        Else
                            cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd " & strRFC & " no es válido."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        End If
                    End If

                Else
                    cValidacion.InfoResultado = "El atributo RfcEmisorCtaOrd es válido."
                    cValidacion.EstadoId = "1"
                    cValidacion.Estado = _rValido
                End If
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strRFC = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosNomBancoOrdExt(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim strNomBancoOrdExt As String
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "315"
                        .Nombre = "Validacion del atributo NomBancoOrdExt."
                        .Descripcion = "Se puede registrar el nombre del banco ordenante, es requerido en caso de ser extranjero."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Puede conformarse desde 1 hasta 300 caracteres."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not pago.Attributes("NomBancoOrdExt") Is Nothing Then
                        Try
                            strNomBancoOrdExt = pago.Attributes("NomBancoOrdExt").Value.Trim
                        Catch ex As Exception
                            strNomBancoOrdExt = ""
                        End Try

                        If strNomBancoOrdExt = "" Then
                            cValidacion.InfoResultado = "El atributo Rfc no es válido. El atributo se encuentra vacio."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        Else
                            If strNomBancoOrdExt <> "" And strNomBancoOrdExt.Length <= 300 Then
                                cValidacion.InfoResultado = "El atributo NomBancoOrdExt " & strNomBancoOrdExt & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo NomBancoOrdExt " & strNomBancoOrdExt & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo NomBancoOrdExt es válido."
                        cValidacion.EstadoId = "1"
                        cValidacion.Estado = _rValido
                    End If
                Next
            ElseIf _version = 3.3 Then
                With cValidacion
                    .ReglaId = "315"
                    .Nombre = "Validacion del atributo NomBancoOrdExt."
                    .Descripcion = "Se puede registrar el nombre del banco ordenante, es requerido en caso de ser extranjero."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Puede conformarse desde 1 hasta 300 caracteres."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("NomBancoOrdExt") Is Nothing Then

                    Try
                        strNomBancoOrdExt = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("NomBancoOrdExt").Value.ToString.Trim
                    Catch ex As Exception
                        strNomBancoOrdExt = ""
                    End Try

                    If strNomBancoOrdExt = "" Then
                        cValidacion.InfoResultado = "El atributo Rfc no es válido. El atributo se encuentra vacio."
                        cValidacion.EstadoId = "2"
                        cValidacion.Estado = _rInvalido
                    Else
                        If strNomBancoOrdExt <> "" And strNomBancoOrdExt.Length <= 300 Then
                            cValidacion.InfoResultado = "El atributo NomBancoOrdExt " & strNomBancoOrdExt & " es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        Else
                            cValidacion.InfoResultado = "El atributo NomBancoOrdExt " & strNomBancoOrdExt & " no es válido."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        End If
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo NomBancoOrdExt es válido."
                    cValidacion.EstadoId = "1"
                    cValidacion.Estado = _rValido
                End If
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strNomBancoOrdExt = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosCtaOrdenante(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim strCtaOrdenante As String
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "316"
                        .Nombre = "Validacion del atributo CtaOrdenante."
                        .Descripcion = "Se puede registrar el número de la cuenta con la que se realizó el pago."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Puede conformarse desde 10 hasta 50 caracteres."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not pago.Attributes("CtaOrdenante") Is Nothing Then
                        Try
                            strCtaOrdenante = pago.Attributes("CtaOrdenante").Value.Trim
                        Catch ex As Exception
                            strCtaOrdenante = ""
                        End Try

                        If strCtaOrdenante = "" Then
                            cValidacion.InfoResultado = "El atributo CtaOrdenante no es válido. El atributo se encuentra vacio."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        Else
                            If strCtaOrdenante <> "" And strCtaOrdenante.Length <= 50 And strCtaOrdenante.Length >= 10 Then
                                cValidacion.InfoResultado = "El atributo CtaOrdenante " & strCtaOrdenante & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo CtaOrdenante " & strCtaOrdenante & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo CtaOrdenante es válido."
                        cValidacion.EstadoId = "1"
                        cValidacion.Estado = _rValido
                    End If
                Next
            ElseIf 3.3 Then
                With cValidacion
                    .ReglaId = "316"
                    .Nombre = "Validacion del atributo CtaOrdenante."
                    .Descripcion = "Se puede registrar el número de la cuenta con la que se realizó el pago."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Puede conformarse desde 10 hasta 50 caracteres."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("CtaOrdenante") Is Nothing Then

                    Try
                        strCtaOrdenante = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("CtaOrdenante").Value.ToString.Trim
                    Catch ex As Exception
                        strCtaOrdenante = ""
                    End Try

                    If strCtaOrdenante = "" Then
                        cValidacion.InfoResultado = "El atributo CtaOrdenante no es válido. El atributo se encuentra vacio."
                        cValidacion.EstadoId = "2"
                        cValidacion.Estado = _rInvalido
                    Else
                        If strCtaOrdenante <> "" And strCtaOrdenante.Length <= 50 And strCtaOrdenante.Length >= 10 Then
                            cValidacion.InfoResultado = "El atributo CtaOrdenante " & strCtaOrdenante & " es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        Else
                            cValidacion.InfoResultado = "El atributo CtaOrdenante " & strCtaOrdenante & " no es válido."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        End If
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo CtaOrdenante es válido."
                    cValidacion.EstadoId = "1"
                    cValidacion.Estado = _rValido
                End If
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
            strCtaOrdenante = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosRfcEmisorCtaBen(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim strRfcEmisorCtaBen As String
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "317"
                        .Nombre = "Validacion del atributo RfcEmisorCtaBen."
                        .Descripcion = "Se puede registrar la clave en el RFC de la entidad operadora de la cuenta destino."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "La clave en el RFC que se registre debe estar en la lista de claves en el RFC inscritas en el SAT."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not pago.Attributes("RfcEmisorCtaBen") Is Nothing Then
                        Try
                            strRfcEmisorCtaBen = pago.Attributes("RfcEmisorCtaBen").Value.Trim
                        Catch ex As Exception
                            strRfcEmisorCtaBen = ""
                        End Try

                        If strRfcEmisorCtaBen = "" Then
                            cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen no es válido. El atributo se encuentra vacio."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        Else
                            If ValidaRFC(strRfcEmisorCtaBen) Then
                                cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen " & strRfcEmisorCtaBen & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen " & strRfcEmisorCtaBen & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen es válido."
                        cValidacion.EstadoId = "1"
                        cValidacion.Estado = _rValido
                    End If
                Next
            ElseIf 3.3 Then
                With cValidacion
                    .ReglaId = "317"
                    .Nombre = "Validacion del atributo RfcEmisorCtaBen."
                    .Descripcion = "Se puede registrar la clave en el RFC de la entidad operadora de la cuenta destino."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "La clave en el RFC que se registre debe estar en la lista de claves en el RFC inscritas en el SAT."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("RfcEmisorCtaBen") Is Nothing Then
                    Try
                        strRfcEmisorCtaBen = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("RfcEmisorCtaBen").Value.ToString.Trim
                    Catch ex As Exception
                        strRfcEmisorCtaBen = ""
                    End Try

                    If strRfcEmisorCtaBen = "" Then
                        cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen no es válido. El atributo se encuentra vacio."
                        cValidacion.EstadoId = "2"
                        cValidacion.Estado = _rInvalido
                    Else
                        If ValidaRFC(strRfcEmisorCtaBen) Then
                            cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen " & strRfcEmisorCtaBen & " es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        Else
                            cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen " & strRfcEmisorCtaBen & " no es válido."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        End If
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo RfcEmisorCtaBen es válido."
                    cValidacion.EstadoId = "1"
                    cValidacion.Estado = _rValido
                End If
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strRfcEmisorCtaBen = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosCtaBeneficiario(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, tipoComprobante As String, vManager As XmlNamespaceManager)
        Dim strCtaBeneficiario As String
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    With cValidacion
                        .ReglaId = "318"
                        .Nombre = "Validacion del atributo CtaBeneficiario."
                        .Descripcion = "Atributo condicional para incorporar el número de cuenta donde se recibió el pago."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Puede conformarse desde 10 hasta 50 caracteres."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    If Not pago.Attributes("CtaBeneficiario") Is Nothing Then
                        Try
                            strCtaBeneficiario = pago.Attributes("CtaBeneficiario").Value.Trim
                        Catch ex As Exception
                            strCtaBeneficiario = ""
                        End Try

                        If strCtaBeneficiario = "" Then
                            cValidacion.InfoResultado = "El atributo CtaOrdenante no es válido. El atributo se encuentra vacio."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        Else
                            If strCtaBeneficiario <> "" And strCtaBeneficiario.Length <= 50 And strCtaBeneficiario.Length >= 10 Then
                                cValidacion.InfoResultado = "El CtaBeneficiario " & strCtaBeneficiario & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El CtaBeneficiario " & strCtaBeneficiario & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        End If
                    Else
                        cValidacion.InfoResultado = "El atributo CtaBeneficiario es válido."
                        cValidacion.EstadoId = "1"
                        cValidacion.Estado = _rValido
                    End If
                Next
            ElseIf 3.3 Then
                With cValidacion
                    .ReglaId = "318"
                    .Nombre = "Validacion del atributo CtaBeneficiario."
                    .Descripcion = "Atributo condicional para incorporar el número de cuenta donde se recibió el pago."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Puede conformarse desde 10 hasta 50 caracteres."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("CtaBeneficiario") Is Nothing Then
                    Try
                        strCtaBeneficiario = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).Item("Pago", nmsp_Pagos).Attributes("CtaBeneficiario").Value.ToString.Trim
                    Catch ex As Exception
                        strCtaBeneficiario = ""
                    End Try

                    If strCtaBeneficiario = "" Then
                        cValidacion.InfoResultado = "El atributo CtaOrdenante no es válido. El atributo se encuentra vacio."
                        cValidacion.EstadoId = "2"
                        cValidacion.Estado = _rInvalido
                    Else
                        If strCtaBeneficiario <> "" And strCtaBeneficiario.Length <= 50 And strCtaBeneficiario.Length >= 10 Then
                            cValidacion.InfoResultado = "El CtaBeneficiario " & strCtaBeneficiario & " es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        Else
                            cValidacion.InfoResultado = "El CtaBeneficiario " & strCtaBeneficiario & " no es válido."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        End If
                    End If
                Else
                    cValidacion.InfoResultado = "El atributo CtaBeneficiario es válido."
                    cValidacion.EstadoId = "1"
                    cValidacion.Estado = _rValido
                End If
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strCtaBeneficiario = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosIdDocumento(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strIdDocumento As String
        Dim nodoDocRelacionado As XmlNodeList
        Dim nodoValidacion As XmlDocumentFragment
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "319"
                            .Nombre = "Se debe registrar el identificador del documento relacionado con el pago."
                            .Descripcion = "Este dato debe ser un folio fiscal de Factura Electrónica."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Puede conformarse desde 16 hasta 36 caracteres alfanuméricos."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("IdDocumento") Is Nothing Then
                            Try
                                strIdDocumento = docto.Attributes("IdDocumento").Value
                            Catch ex As Exception
                                strIdDocumento = ""
                            End Try

                            If strIdDocumento = "" Then
                                cValidacion.InfoResultado = "El atributo Rfc no es válido. El atributo se encuentra vacio."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            Else
                                If ValidaIdDocumento(strIdDocumento) Then
                                    cValidacion.InfoResultado = "El atributo strIdDocumento " & strIdDocumento & " es válido."
                                    cValidacion.EstadoId = "1"
                                    cValidacion.Estado = _rValido
                                Else
                                    cValidacion.InfoResultado = "El atributo strIdDocumento " & strIdDocumento & " no es válido."
                                    cValidacion.EstadoId = "2"
                                    cValidacion.Estado = _rInvalido
                                End If
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo strIdDocumento no es válido. Se quiere el atributo strIdDocumento."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        End If
                    Next
                Next
            ElseIf 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "319"
                            .Nombre = "Se debe registrar el identificador del documento relacionado con el pago."
                            .Descripcion = "Este dato debe ser un folio fiscal de Factura Electrónica."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Puede conformarse desde 16 hasta 36 caracteres alfanuméricos."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("IdDocumento") Is Nothing Then
                            Try
                                strIdDocumento = docto.Attributes("IdDocumento").Value
                            Catch ex As Exception
                                strIdDocumento = ""
                            End Try

                            If strIdDocumento = "" Then
                                cValidacion.InfoResultado = "El atributo Rfc no es válido. El atributo se encuentra vacio."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            Else
                                If ValidaIdDocumento(strIdDocumento) Then
                                    cValidacion.InfoResultado = "El atributo strIdDocumento " & strIdDocumento & " es válido."
                                    cValidacion.EstadoId = "1"
                                    cValidacion.Estado = _rValido
                                Else
                                    cValidacion.InfoResultado = "El atributo strIdDocumento " & strIdDocumento & " no es válido."
                                    cValidacion.EstadoId = "2"
                                    cValidacion.Estado = _rInvalido
                                End If
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo strIdDocumento no es válido. Se quiere el atributo strIdDocumento."
                            cValidacion.EstadoId = "2"
                            cValidacion.Estado = _rInvalido
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            nodoDocRelacionado = Nothing
            strIdDocumento = Nothing
            pagosList = Nothing
            cValidacion = Nothing
            nodoValidacion = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosSerie(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strSerie As String
        Dim nodoDocRelacionado As XmlNodeList
        Dim nodoValidacion As XmlDocumentFragment
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass

                        With cValidacion
                            .ReglaId = "320'"
                            .Nombre = "Validacion del atributo Serie."
                            .Descripcion = "Se puede registrar la serie del comprobante para control interno del contribuyente."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Acepta una cadena de caracteres desde 2 hasta 25."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("Serie") Is Nothing Then
                            Try
                                strSerie = docto.Attributes("Serie").Value
                            Catch ex As Exception
                                strSerie = ""
                            End Try

                            If strSerie <> "" And strSerie.Length <= 25 Then
                                cValidacion.InfoResultado = "El atributo Serie " & strSerie & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo Serie " & strSerie & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo Serie es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        End If
                    Next
                Next
            ElseIf _version = 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "320'"
                            .Nombre = "Validacion del atributo Serie."
                            .Descripcion = "Se puede registrar la serie del comprobante para control interno del contribuyente."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Acepta una cadena de caracteres desde 2 hasta 25."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("Serie") Is Nothing Then
                            Try
                                strSerie = docto.Attributes("Serie").Value
                            Catch ex As Exception
                                strSerie = ""
                            End Try

                            If strSerie <> "" And strSerie.Length <= 25 Then
                                cValidacion.InfoResultado = "El atributo Serie " & strSerie & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo Serie " & strSerie & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo Serie es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strSerie = Nothing
            nodoDocRelacionado = Nothing
            cValidacion = Nothing
            nodoValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosFolio(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strFolio As String
        Dim nodoDocRelacionado As XmlNodeList
        Dim nodoValidacion As XmlDocumentFragment
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "321"
                            .Nombre = "Validacion del atributo Folio."
                            .Descripcion = "Se puede registrar el folio del comprobante para control interno del contribuyente."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Puede conformarse desde 1 hasta 40 caracteres."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("Folio") Is Nothing Then
                            Try
                                strFolio = docto.Attributes("Folio").Value
                            Catch ex As Exception
                                strFolio = ""
                            End Try

                            If strFolio <> "" And strFolio.Length <= 40 Then
                                cValidacion.InfoResultado = "El atributo Folio " & strFolio & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo Folio " & strFolio & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo Folio es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        End If
                    Next
                Next
            ElseIf _version = 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "321"
                            .Nombre = "Validacion del atributo Folio."
                            .Descripcion = "Se puede registrar el folio del comprobante para control interno del contribuyente."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Puede conformarse desde 1 hasta 40 caracteres."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("Folio") Is Nothing Then
                            Try
                                strFolio = docto.Attributes("Folio").Value
                            Catch ex As Exception
                                strFolio = ""
                            End Try

                            If strFolio <> "" And strFolio.Length <= 40 Then
                                cValidacion.InfoResultado = "El atributo Folio " & strFolio & " es válido."
                                cValidacion.EstadoId = "1"
                                cValidacion.Estado = _rValido
                            Else
                                cValidacion.InfoResultado = "El atributo Folio " & strFolio & " no es válido."
                                cValidacion.EstadoId = "2"
                                cValidacion.Estado = _rInvalido
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo Folio es válido."
                            cValidacion.EstadoId = "1"
                            cValidacion.Estado = _rValido
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strFolio = Nothing
            nodoDocRelacionado = Nothing
            cValidacion = Nothing
            nodoValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosMonedaDR(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strResultado As String = "", _
            strClave As String = ""
        Dim nodoDocRelacionado As XmlNodeList
        Dim nodoValidacion As XmlDocumentFragment
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "322"
                            .Nombre = "Validación de clave de la MonedaDR."
                            .Descripcion = "Se debe registrar la clave de la moneda utilizada en los importes del documento relacionado."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Valida la clave agrupadora. Clasifica la MonedaDR conforme al catálogo publicado en el portal del SAT en internet."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("MonedaDR") Is Nothing Then
                            Try
                                strClave = docto.Attributes("MonedaDR").Value
                            Catch ex As Exception
                                strClave = ""
                            End Try

                            If strClave <> "" Then
                                strResultado = ObtieneMoneda(strClave)
                            Else
                                strResultado = ""
                            End If

                            If strResultado = "" Or strResultado = "XXX" Then
                                cValidacion.InfoResultado = String.Format("No se encontró la clave {0} de MonedaDR en el catálogo del SAT.", strClave)
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo MonedaDR es válido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo MonedaDR es Inválido. Se requiere el atributo MonedaDR"
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Next
                Next
            ElseIf 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "322"
                            .Nombre = "Validación de clave de la MonedaDR."
                            .Descripcion = "Se debe registrar la clave de la moneda utilizada en los importes del documento relacionado."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Valida la clave agrupadora. Clasifica la MonedaDR conforme al catálogo publicado en el portal del SAT en internet."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("MonedaDR") Is Nothing Then
                            Try
                                strClave = docto.Attributes("MonedaDR").Value
                            Catch ex As Exception
                                strClave = ""
                            End Try

                            If strClave <> "" Then
                                strResultado = ObtieneMoneda(strClave)
                            Else
                                strResultado = ""
                            End If

                            If strResultado = "" Or strResultado = "XXX" Then
                                cValidacion.InfoResultado = String.Format("No se encontró la clave {0} de MonedaDR en el catálogo del SAT.", strClave)
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo MonedaDR es válido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo MonedaDR es Inválido. Se requiere el atributo MonedaDR"
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strClave = Nothing
            nodoDocRelacionado = Nothing
            cValidacion = Nothing
            nodoValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosTipoCambioDR(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strResultado As String = "", _
            strClave As String = "", _
            strEquivalenciaDR As Decimal = 0
        Dim nodoRelacionado As XmlNodeList
        Dim pagosList As XmlNodeList
        Dim nodoValidacion As XmlDocumentFragment

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    Dim strMonedaP = Nothing
                    strMonedaP = pago.Attributes("MonedaP").Value

                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "323"
                            .Nombre = "Validación de clave de EquivalenciaDR."
                            .Descripcion = "Es el tipo de cambio correspondiente a la moneda registrada en el documento relacionado."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Se debe registrar el número de unidades de la moneda señalada en el documento relacionado que equivale a una unidad de la moneda de pago."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        Dim strMonedaDR = Nothing

                        If Not docto.Attributes("EquivalenciaDR") Is Nothing Then
                            Try
                                strMonedaDR = docto.Attributes("MonedaDR").Value
                            Catch ex As Exception
                                strMonedaDR = ""
                            End Try

                            Try
                                strEquivalenciaDR = Convert.ToDecimal(docto.Attributes("EquivalenciaDR").Value)
                            Catch ex As Exception
                            End Try

                            'Si son diferentes valida el EquivalenciaDR
                            If strMonedaDR <> strMonedaP AndAlso strMonedaP <> "MXN" Then
                                If strEquivalenciaDR > 1 Then
                                    cValidacion.InfoResultado = "El atributo EquivalenciaDR es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El atributo EquivalenciaDR se debe registrar."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                                'Si las monedas son igual a MXN se debe registrar EquivalencaDR
                            ElseIf strMonedaP = "MXN" And strMonedaDR = "MXN" Then
                                If Not docto.Attributes("EquivalenciaDR") Is Nothing Then
                                    cValidacion.InfoResultado = "El atributo EquivalenciaDR es Inválido. El atributo no debe existir."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                Else
                                    If strEquivalenciaDR = 1 Then
                                        cValidacion.InfoResultado = "El atributo EquivalenciaDR es válido."
                                        cValidacion.Estado = _rValido
                                        cValidacion.EstadoId = "1"
                                    Else
                                        cValidacion.InfoResultado = "El atributo EquivalenciaDR es Inválido. Debe agregar el valor 1."
                                        cValidacion.Estado = _rInvalido
                                        cValidacion.EstadoId = "2"
                                    End If
                                End If
                                'Si el valor strMonedaDR es MXN y diferente al valor registra do en el campo MonedaP, el campo TipoCambioDR debe tener el valor "1".
                            ElseIf strMonedaDR = "MXN" AndAlso strMonedaDR <> strMonedaP Then
                                If strEquivalenciaDR = 1 Then
                                    cValidacion.InfoResultado = "El atributo EquivalenciaDR es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El atributo EquivalenciaDR es Inválido."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            End If
                        End If
                    Next
                Next
            ElseIf _version = 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    Dim strMonedaP = Nothing
                    strMonedaP = pago.Attributes("MonedaP").Value

                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "323"
                            .Nombre = "Validación de clave de TipoCambioDR."
                            .Descripcion = "Es el tipo de cambio correspondiente a la moneda registrada en el documento relacionado."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Se debe registrar el número de unidades de la moneda señalada en el documento relacionado que equivale a una unidad de la moneda de pago."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        Dim strMonedaDR = Nothing

                        If Not docto.Attributes("TipoCambioDR") Is Nothing Then
                            Try
                                strMonedaDR = docto.Attributes("MonedaDR").Value
                            Catch ex As Exception
                                strMonedaDR = ""
                            End Try

                            Try
                                strEquivalenciaDR = Convert.ToDecimal(docto.Attributes("TipoCambioDR").Value)
                            Catch ex As Exception
                            End Try

                            'Si son diferentes valida el TipoCambioDR
                            If strMonedaDR <> strMonedaP AndAlso strMonedaP <> "MXN" Then
                                If strEquivalenciaDR > 1 Then
                                    cValidacion.InfoResultado = "El atributo TipoCambioDR es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El atributo TipoCambioDR es Inválido. Se debe Registrar el TipoCambioDR."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                                'Si las monedas son igual a MXN no se debe registrar TipoCambioDR
                            ElseIf strMonedaP = "MXN" And strMonedaDR = "MXN" Then
                                If Not docto.Attributes("TipoCambioDR") Is Nothing Then
                                    cValidacion.InfoResultado = "El atributo TipoCambioDR es Inválido. El atributo no debe existir."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                                'Si el valor strMonedaDR es MXN y diferente al valor registra do en el campo MonedaP, el campo TipoCambioDR debe tener el valor "1".
                            ElseIf strMonedaDR = "MXN" AndAlso strMonedaDR <> strMonedaP Then
                                If strEquivalenciaDR = 1 Then
                                    cValidacion.InfoResultado = "El atributo TipoCambioDR es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El atributo TipoCambioDR es Inválido."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            End If
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            nodoRelacionado = Nothing
            strClave = Nothing
            strEquivalenciaDR = Nothing
            cValidacion = Nothing
            nodoValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosMetodoDePagoDR(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strResultado As String = "", _
           strMetodoDePagoDR As String = ""
        Dim nodoDocRelacionado As XmlNodeList
        Dim nodoValidacion As XmlDocumentFragment
        Dim pagosList As XmlNodeList

        Try
            If _version = 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "324"
                            .Nombre = "Validación del atributo MetodoDePagoDR."
                            .Descripcion = "La clave de método de pago se encuentra incluida en el catálogo c_MetodoPago."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Se debe registrar la clave PPD (Pago en parcialidaes o diferido) que se registró en el campo MetodoPago del documento relacionado."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("MetodoDePagoDR") Is Nothing Then
                            ''Se establece el valor a buscar
                            Try
                                strMetodoDePagoDR = docto.Attributes("MetodoDePagoDR").Value
                            Catch ex As Exception
                                strMetodoDePagoDR = ""
                            End Try

                            If strMetodoDePagoDR <> "" Then
                                strResultado = ObtieneMetodoPago(strMetodoDePagoDR)
                            Else
                                strResultado = ""
                            End If

                            If strResultado = "" Then
                                cValidacion.InfoResultado = String.Format("No se encontró la clave {0} de MetodoDePagoDR en el catálogo del SAT.", strMetodoDePagoDR)
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo MetodoDePagoDR es válido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo MetodoDePagoDR es Inválido. Se requiere el atributo MetodoDePagoDR"
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strResultado = Nothing
            strMetodoDePagoDR = Nothing
            nodoDocRelacionado = Nothing
            cValidacion = Nothing
            nodoValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosNumParcialidad(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strNumParcialidad As String = ""
        Dim nodoDocRelacionado As XmlNodeList
        Dim nodoValidacion As XmlDocumentFragment
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "325"
                            .Nombre = "Validación del atributo NumParcialidad."
                            .Descripcion = "Es el número de parcialidad que corresponde al pago."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Es requerido cuando MetodoDePagoDR contiene PPD (Pago en parcialidades o diferido)."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If docto.Attributes("MetodoDePagoDR").Value = "PPD" Then

                            If Not docto.Attributes("NumParcialidad") Is Nothing Then
                                ''Se establece el valor a buscar
                                Try
                                    strNumParcialidad = docto.Attributes("NumParcialidad").Value
                                Catch ex As Exception
                                    strNumParcialidad = ""
                                End Try

                                If strNumParcialidad <> "" And (strNumParcialidad) >= 1 Then
                                    cValidacion.InfoResultado = "El contenido del atributo NumParcialidad es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El contenido del atributo NumParcialidad es inválido."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo NumParcialidad es inválido. Se requiere cuando el NumParcialidad es igual PPD pago en parcialidades o difereido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        End If
                    Next
                Next
            ElseIf 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "325"
                            .Nombre = "Validación del atributo NumParcialidad."
                            .Descripcion = "Es el número de parcialidad que corresponde al pago."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Es requerido cuando MetodoDePagoDR contiene PPD (Pago en parcialidades o diferido)."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If docto.Attributes("MetodoDePagoDR").Value = "PPD" Then

                            If Not docto.Attributes("NumParcialidad") Is Nothing Then
                                ''Se establece el valor a buscar
                                Try
                                    strNumParcialidad = docto.Attributes("NumParcialidad").Value
                                Catch ex As Exception
                                    strNumParcialidad = ""
                                End Try

                                If strNumParcialidad <> "" And (strNumParcialidad) >= 1 Then
                                    cValidacion.InfoResultado = "El contenido del atributo NumParcialidad es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El contenido del atributo NumParcialidad es inválido."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo NumParcialidad es inválido. Se requiere cuando el NumParcialidad es igual PPD pago en parcialidades o difereido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strNumParcialidad = Nothing
            nodoDocRelacionado = Nothing
            cValidacion = Nothing
            nodoValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosImpSaldoAnt(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strImpSaldoAnt As String = ""
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "326"
                            .Nombre = "Validación del atributo ImpSaldoAnt."
                            .Descripcion = "Este dato debe ser mayor a 0."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Es requerido cuando MetodoDePagoDR contiene PPD (Pago en parcialidades o diferido)."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("ImpSaldoAnt") Is Nothing Then
                            ''Se establece el valor a buscar
                            Try
                                strImpSaldoAnt = docto.Attributes("ImpSaldoAnt").Value
                            Catch ex As Exception
                                strImpSaldoAnt = ""
                            End Try

                            Dim saldoAnterior = Convert.ToDecimal(strImpSaldoAnt)

                            If strImpSaldoAnt <> "" And saldoAnterior > 0 Then
                                cValidacion.InfoResultado = "El contenido del atributo ImpSaldoAnt es válido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo ImpSaldoAnt es inválido."
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            End If
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo ImpSaldoAnt es requerido."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Next
                Next
            ElseIf 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "326"
                            .Nombre = "Validación del atributo ImpSaldoAnt."
                            .Descripcion = "Este dato debe ser mayor a 0."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Es requerido cuando MetodoDePagoDR contiene PPD (Pago en parcialidades o diferido)."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If docto.Attributes("MetodoDePagoDR").Value = "PPD" Then
                            If Not docto.Attributes("ImpSaldoAnt") Is Nothing Then
                                ''Se establece el valor a buscar
                                Try
                                    strImpSaldoAnt = docto.Attributes("ImpSaldoAnt").Value
                                Catch ex As Exception
                                    strImpSaldoAnt = ""
                                End Try

                                Dim saldoAnterior = Convert.ToDecimal(strImpSaldoAnt)

                                If strImpSaldoAnt <> "" And saldoAnterior > 0 Then
                                    cValidacion.InfoResultado = "El contenido del atributo ImpSaldoAnt es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El contenido del atributo ImpSaldoAnt es inválido."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo ImpSaldoAnt es inválido. Se requiere cuando el ImpSaldoAnt es igual PPD pago en parcialidades o difereido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strImpSaldoAnt = Nothing
            cValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosImpPagado(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strImpPagado As String = ""
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "327"
                            .Nombre = "Validación del atributo ImpPagado."
                            .Descripcion = "Es el importe pagado que corresponde al docmento relacionado."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Este dato es obligatorio cuando exista más de un documento relacionado o cuando exista un documento relacionado y el campo TipoCambioDR tiene un valor."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("ImpPagado") Is Nothing Then
                            ''Se establece el valor a buscar
                            Try
                                strImpPagado = docto.Attributes("ImpPagado").Value
                            Catch ex As Exception
                                strImpPagado = ""
                            End Try

                            Dim importePagado = Convert.ToDecimal(strImpPagado)

                            If strImpPagado <> "" And importePagado > 0 Then
                                cValidacion.InfoResultado = "El contenido del atributo ImpPagado es válido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo ImpPagado es inválido."
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            End If
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo ImpPagado es requerido."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Next
                Next
            ElseIf 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "327"
                            .Nombre = "Validación del atributo ImpPagado."
                            .Descripcion = "Es el importe pagado que corresponde al docmento relacionado."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Este dato es obligatorio cuando exista más de un documento relacionado o cuando exista un documento relacionado y el campo TipoCambioDR tiene un valor."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If docto.Attributes("MetodoDePagoDR").Value = "PPD" Then
                            If Not docto.Attributes("ImpPagado") Is Nothing Then
                                ''Se establece el valor a buscar
                                Try
                                    strImpPagado = docto.Attributes("ImpPagado").Value
                                Catch ex As Exception
                                    strImpPagado = ""
                                End Try

                                Dim importePagado = Convert.ToDecimal(strImpPagado)

                                If strImpPagado <> "" And importePagado > 0 Then
                                    cValidacion.InfoResultado = "El contenido del atributo ImpPagado es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El contenido del atributo ImpPagado es inválido."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo ImpPagado es inválido. Se requiere cuando el ImpPagado es igual PPD pago en parcialidades o difereido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strImpPagado = Nothing
            cValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosImpSaldoInsoluto(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim strImpSaldoInsoluto As Decimal = 0
        Dim strImpSaldoAnt As Decimal = 0
        Dim strImpPagado As Decimal = 0
        Dim strRestaImpSaldoInsoluto As Decimal = 0
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "328"
                            .Nombre = "Validación del atributo ImpSaldoInsoluto."
                            .Descripcion = "Es la diferencia entre el importe del saldo anterior y el monto del pago."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Es requerido cuando MetodoDePagoDR contiene PPD (Pago en parcialidades o diferido)."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("ImpSaldoInsoluto") Is Nothing Then
                            ''Se establece el valor a buscar
                            Try
                                strImpSaldoInsoluto = docto.Attributes("ImpSaldoInsoluto").Value
                                strImpSaldoAnt = docto.Attributes("ImpSaldoAnt").Value
                                strImpPagado = docto.Attributes("ImpPagado").Value
                            Catch ex As Exception
                                strImpSaldoInsoluto = 0
                                strImpSaldoAnt = 0
                                strImpPagado = 0
                            End Try

                            'RE REALIZA LA RESTAS DEL IMPSALDOANT MENOS IMPPAGADO
                            Try
                                strRestaImpSaldoInsoluto = strImpSaldoAnt - strImpPagado
                            Catch ex As Exception
                                strRestaImpSaldoInsoluto = 0
                            End Try

                            If strImpSaldoInsoluto >= 0 AndAlso strRestaImpSaldoInsoluto = strImpSaldoInsoluto Then
                                cValidacion.InfoResultado = "El contenido del atributo ImpSaldoInsoluto es válido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo ImpSaldoInsoluto es inválido."
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            End If
                        Else
                            cValidacion.InfoResultado = "El contenido del atributo ImpSaldoInsoluto es inválido. Se requiere cuando el ImpSaldoInsoluto es igual PPD pago en parcialidades o difereido."
                            cValidacion.Estado = _rValido
                            cValidacion.EstadoId = "1"
                        End If
                    Next
                Next
            ElseIf 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago10:DoctoRelacionado", vManager)
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "328"
                            .Nombre = "Validación del atributo ImpSaldoInsoluto."
                            .Descripcion = "Es la diferencia entre el importe del saldo anterior y el monto del pago."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Es requerido cuando MetodoDePagoDR contiene PPD (Pago en parcialidades o diferido)."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If docto.Attributes("MetodoDePagoDR").Value = "PPD" Then

                            If Not docto.Attributes("ImpSaldoInsoluto") Is Nothing Then
                                ''Se establece el valor a buscar
                                Try
                                    strImpSaldoInsoluto = docto.Attributes("ImpSaldoInsoluto").Value
                                    strImpSaldoAnt = docto.Attributes("ImpSaldoAnt").Value
                                    strImpPagado = docto.Attributes("ImpPagado").Value
                                Catch ex As Exception
                                    strImpSaldoInsoluto = 0
                                    strImpSaldoAnt = 0
                                    strImpPagado = 0
                                End Try

                                'RE REALIZA LA RESTAS DEL IMPSALDOANT MENOS IMPPAGADO
                                Try
                                    strRestaImpSaldoInsoluto = strImpSaldoAnt - strImpPagado
                                Catch ex As Exception
                                    strRestaImpSaldoInsoluto = 0
                                End Try

                                If strImpSaldoInsoluto >= 0 AndAlso strRestaImpSaldoInsoluto = strImpSaldoInsoluto Then
                                    cValidacion.InfoResultado = "El contenido del atributo ImpSaldoInsoluto es válido."
                                    cValidacion.Estado = _rValido
                                    cValidacion.EstadoId = "1"
                                Else
                                    cValidacion.InfoResultado = "El contenido del atributo ImpSaldoInsoluto es inválido."
                                    cValidacion.Estado = _rInvalido
                                    cValidacion.EstadoId = "2"
                                End If
                            Else
                                cValidacion.InfoResultado = "El contenido del atributo ImpSaldoInsoluto es inválido. Se requiere cuando el ImpSaldoInsoluto es igual PPD pago en parcialidades o difereido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            End If
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "3"
            cValidacion.Estado = _rAlerta
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            strImpSaldoInsoluto = Nothing
            cValidacion = Nothing
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosImpuestos(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    cValidacion = New ValidacionClass
                    With cValidacion
                        .ReglaId = "329"
                        .Nombre = "Validación el Nodo Impuesto en DoctoRelacionado no debe existir."
                        .Descripcion = "Este nodo no debe existir."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Este nodo no debe existir."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    If Not pago.Item("ImpuestosP", nmsp_Pagos) Is Nothing Then
                        cValidacion.InfoResultado = "El nodo Impuestos es inválido. No debe existir."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    Else
                        cValidacion.InfoResultado = "El nodo Impuestos es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    End If
                Next
            ElseIf 3.3 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago10:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    cValidacion = New ValidacionClass
                    With cValidacion
                        .ReglaId = "329"
                        .Nombre = "Validación el Nodo Impuesto en DoctoRelacionado no debe existir."
                        .Descripcion = "Este nodo no debe existir."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Este nodo no debe existir."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    If Not pago.Item("Impuestos", nmsp_Pagos) Is Nothing Then
                        cValidacion.InfoResultado = "El nodo Impuestos es inválido. No debe existir."
                        cValidacion.Estado = _rInvalido
                        cValidacion.EstadoId = "2"
                    Else
                        cValidacion.InfoResultado = "El nodo Impuestos es válido."
                        cValidacion.Estado = _rValido
                        cValidacion.EstadoId = "1"
                    End If
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub
#End Region

#Region "Nomina12 Emisor"

    Sub GPO3_Valida_Nomina12_Emisor_Curp(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _rfcEmisor As String = ""

        Try
            With cValidacion
                .ReglaId = "330"
                .Nombre = "Validación del atributo Curp del nodo Nomina12:Emisor."
                .Descripcion = "Se puede registrar la CURP del empleador (emisor) del comprobante de nómina cuando se trate de una persona física."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "En el caso de personas morales, éstas no cuentan con CURP, por lo tanto no se debe registrar información en este campo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _rfcEmisor = xmlDoc("Comprobante", ns_cfd).Item("Emisor", ns_cfd).Attributes("Rfc").Value.Trim
            Catch ex As Exception
            End Try

            If _rfcEmisor.Length = 13 Then
                If _rfcEmisor <> "" Then
                    cValidacion.InfoResultado = "El atributo Curp es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo Curp no contiene información."
                    cValidacion.Estado = _rAlerta
                    cValidacion.EstadoId = "3"
                End If
            ElseIf _rfcEmisor.Length = 12 Then
                If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Emisor", _nmsp_Nomina12).Attributes("Curp") Is Nothing Then
                    cValidacion.InfoResultado = "El atributo Curp no debe existir."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                Else
                    cValidacion.InfoResultado = "El atributo Curp es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                End If
            Else
                cValidacion.InfoResultado = "El atributo Curp es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _rfcEmisor = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Emisor_RegistroPatronal(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _tipoContrato As String = ""
        Dim _registroPatronal As String = ""

        Try
            With cValidacion
                .ReglaId = "331"
                .Nombre = "Validación del atributo RegistroPatronal del nodo Nomina12:Emisor."
                .Descripcion = "Atributo condicional para expresar el registro patronal."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Clave de ramo - pagaduría o la que le asigne la institución de seguridad social al patrón, a 20 posiciones máximo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _tipoContrato = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoContrato").Value.Trim
            Catch ex As Exception
            End Try

            If _tipoContrato = "01" Or _tipoContrato = "02" Or _tipoContrato = "03" Or _tipoContrato = "04" Or _tipoContrato = "05" Or _tipoContrato = "06" Or _tipoContrato = "07" Or _tipoContrato = "08" Then
                Try
                    _registroPatronal = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Emisor", _nmsp_Nomina12).Attributes("RegistroPatronal").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaRegistroPatronal(_registroPatronal) Then
                    cValidacion.InfoResultado = "El atributo RegistroPatronal es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo RegistroPatronal es no cumple con el Patrón establecida por el SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El atributo RegistroPatronal es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _tipoContrato = Nothing
            _registroPatronal = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Emisor_RfcPatronOrigen(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _rfcPatronOrigen As String = ""

        Try
            With cValidacion
                .ReglaId = "332"
                .Nombre = "Validación del atributo RfcPatronOrigen del nodo Nomina12:Emisor."
                .Descripcion = "Se puede registrar la clave en el RFC de la persona que fungió como patrón cuando el pago al trabajador o extrabajador se realice a través de un tercero."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El proveedor de certificación validará que en los sistemas del SAT exista el RFC del patrón origen como RFC inscrito y no cancelado."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Emisor", _nmsp_Nomina12).Attributes("RfcPatronOrigen") Is Nothing Then

                Try
                    _rfcPatronOrigen = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Emisor", _nmsp_Nomina12).Attributes("RfcPatronOrigen").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaRFC(_rfcPatronOrigen) Then
                    cValidacion.InfoResultado = "El atributo RfcPatronOrigen es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo RfcPatronOrigen del patrón origen como RFC inscrito y no cancelado. No existe en los sistemas del SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo RegistroPatronal es válido."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _rfcPatronOrigen = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Emisor_OrigenRecurso(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _origenRecurso As String = ""

        Try
            With cValidacion
                .ReglaId = "333"
                .Nombre = "Validación del atributo OrigenRecurso del nodo Nomina12:Emisor."
                .Descripcion = "Se debe registrar el origen del recurso (ingresos propios, ingresos federales o ingresos mixtos)."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo requerido para identificar el origen del recurso utilizado para el pago de nómina del personal que presta o desempeña un servicio personal subordinado o asimilado a salarios en las dependencias."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Emisor", _nmsp_Nomina12).Item("EntidadSNFC", _nmsp_Nomina12).Attributes("OrigenRecurso") Is Nothing Then

                Try
                    _origenRecurso = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Emisor", _nmsp_Nomina12).Item("EntidadSNFC", _nmsp_Nomina12).Attributes("OrigenRecurso").Value.Trim
                Catch ex As Exception
                End Try

                If _origenRecurso.ToUpper = "IP" Or _origenRecurso.ToUpper = "IF" Or _origenRecurso.ToUpper = "IM" Then
                    cValidacion.InfoResultado = "El atributo OrigenRecurso es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo OrigenRecurso no se encuentran incluido en el Catálogo c_OrigenRecurso publicado en el Portal del SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo OrigenRecurso es requerido."
                cValidacion.Estado = _rInvalido
                cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _origenRecurso = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Emisor_MontoRecursoPropio(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _montoRecursoPropio As String = ""
        Dim _totalPercepciones As Decimal = 0
        Dim _totalOtrosPagos As Decimal = 0

        Try
            With cValidacion
                .ReglaId = "334"
                .Nombre = "Validación del atributo MontoRecursoPropio del nodo Nomina12:Emisor."
                .Descripcion = "Cuando se señale que el origen del recurso es por ingresos mixtos, se debe registrar únicamente el importe bruto de los ingresos propios."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Atributo condicional para expresar el monto del recurso pagado con cargo a sus participaciones u otros ingresos locales (importe bruto de los ingresos propios, es decir total de gravados y exentos), cuando el origen es mixto."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Emisor", _nmsp_Nomina12).Item("EntidadSNFC", _nmsp_Nomina12).Attributes("MontoRecursoPropio") Is Nothing Then

                Try
                    _montoRecursoPropio = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Emisor", _nmsp_Nomina12).Item("EntidadSNFC", _nmsp_Nomina12).Attributes("MontoRecursoPropio").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    _totalPercepciones = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalPercepciones").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    _totalOtrosPagos = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Attributes("TotalOtrosPagos").Value.Trim
                Catch ex As Exception
                End Try

                If _montoRecursoPropio < _totalPercepciones + _totalOtrosPagos Then
                    cValidacion.InfoResultado = "El atributo MontoRecursoPropio es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El valor del atributo MontoRecursoPropio debe ser menor que la suma de los campos TotalPercepciones y TotalOtrosPagos."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            Else
                cValidacion.InfoResultado = "El atributo MontoRecursoPropio es opcional."
                cValidacion.Estado = _rInvalido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _montoRecursoPropio = Nothing
            _totalPercepciones = Nothing
            _totalOtrosPagos = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_Curp(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _rfcReceptor As String = ""
        Dim _curp As String = ""

        Try
            With cValidacion
                .ReglaId = "335"
                .Nombre = "Validación del atributo Curp del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar la CURP del empleador (receptor) del comprobante de nómina cuando se trate de una persona física."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Las personas morales no pueden ser receptoras de un comprobante fiscal por concepto de nómina y por ende no son trabajadores, ni cuentan con CURP."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _rfcReceptor = xmlDoc("Comprobante", ns_cfd).Item("Receptor", ns_cfd).Attributes("Rfc").Value.Trim
            Catch ex As Exception
            End Try

            If _rfcReceptor.Length = 12 Then
                cValidacion.InfoResultado = "El RFC Receptor es una persona moral. Las personas morales no pueden ser receptoras de un comprobante fiscal por concepto de nómina y por ende no son trabajadores, ni cuentan con CURP."
                cValidacion.Estado = _rInvalido
                cValidacion.EstadoId = "2"
            ElseIf _rfcReceptor.Length = 13 Then
                Try
                    _curp = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Curp").Value.Trim
                Catch ex As Exception
                End Try

                If _curp <> "" Then
                    cValidacion.InfoResultado = "El atributo Curp del nodo Nomina12:Receptor es válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo Curp del nodo Nomina12:Receptor es Inválido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                End If
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _rfcReceptor = Nothing
            _curp = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_NumSeguridadSocial(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _numSeguridadSocial As String = ""

        Try
            With cValidacion
                .ReglaId = "336"
                .Nombre = "Validación del atributo NumSeguridadSocial del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar el número de seguridad social del trabajador otorgado por el instituto de seguridad social al cual se encuentra afiliado."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe ingresar cuando se cuente con él, o se esté obligado conforme a otras disposiciones distintas a las fiscales."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("NumSeguridadSocial") Is Nothing Then

                Try
                    _numSeguridadSocial = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("NumSeguridadSocial").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaNumSeguridadSocial(_numSeguridadSocial) Then
                    cValidacion.InfoResultado = "El atributo NumSeguridadSocial del nodo Nomina12:Receptor es Válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo NumSeguridadSocial del nodo Nomina12:Receptor no cumple con el Patrón establecido por el SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El atributo NumSeguridadSocial del nodo Nomina12:Receptor es opcional."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _numSeguridadSocial = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_FechaInicioRelLaboral(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _fechaInicioRelLaboral As String = ""

        Try
            With cValidacion
                .ReglaId = "337"
                .Nombre = "Validación del atributo FechaInicioRelLaboral del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar la fecha de inicio de la relación laboral entre el empleador y el empleado."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se expresa en la forma aaaa-mm-dd de acuerdo con la especificación ISO 8601."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("FechaInicioRelLaboral") Is Nothing Then

                Try
                    _fechaInicioRelLaboral = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("FechaInicioRelLaboral").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaFecha_aaaammdd(_fechaInicioRelLaboral) Then
                    cValidacion.InfoResultado = "El atributo FechaInicioRelLaboral del nodo Nomina12:Receptor es Válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo FechaInicioRelLaboral del nodo Nomina12:Receptor no cumple con el Patrón establecido por el SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El atributo FechaInicioRelLaboral del nodo Nomina12:Receptor es opcional."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _fechaInicioRelLaboral = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_Antiguedad(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _atiguedad As String = ""

        Try
            With cValidacion
                .ReglaId = "338"
                .Nombre = "Validación del atributo Antigüedad del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar el número de semanas o el periodo de años, meses y días (año calendario) en que el empleado ha mantenido relación laboral con el empleador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el número de semanas o el periodo de años, meses y días (año calendario) en que el empleado ha mantenido relación laboral con el empleador."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Antigüedad") Is Nothing Then

                Try
                    _atiguedad = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Antigüedad").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaAntiguedad(_atiguedad) Then
                    cValidacion.InfoResultado = "El atributo Antigüedad del nodo Nomina12:Receptor es Válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo Antigüedad del nodo Nomina12:Receptor no cumple con el Patrón establecido por el SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El atributo Antigüedad del nodo Nomina12:Receptor es opcional."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _atiguedad = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_TipoContrato(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _tipoContrato As String = ""

        Try
            With cValidacion
                .ReglaId = "339"
                .Nombre = "Validación del atributo TipoContrato del nodo Nomina12:Receptor."
                .Descripcion = "Se debe registrar la clave del tipo de contrato laboral que tiene el trabajador con su empleador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Las claves de los distintos tipos de contrato se encuentran  incluidas en el catálogo c_TipoContrato publicado en el Portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoContrato") Is Nothing Then

                Try
                    _tipoContrato = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoContrato").Value.Trim
                Catch ex As Exception
                End Try

                If ObtieneTipoContrato(_tipoContrato) Then
                    cValidacion.InfoResultado = "El atributo TipoContrato del nodo Nomina12:Receptor es Válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo TipoContrato del nodo Nomina12:Receptor no se encuentran incluido en el catálogo c_TipoContrato publicado en el Portal del SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El atributo TipoContrato del nodo Nomina12:Receptor es requerido."
                cValidacion.Estado = _rInvalido
                cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _tipoContrato = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_Sindicalizado(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _sindicalizado As String = ""

        Try
            With cValidacion
                .ReglaId = "340"
                .Nombre = "Validación del atributo Sindicalizado del nodo Nomina12:Receptor."
                .Descripcion = "Atributo opcional para indicar si el trabajador está asociado a un sindicato."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Si se omite se asume que no está asociado a algún sindicato."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Sindicalizado") Is Nothing Then

                Try
                    _sindicalizado = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Sindicalizado").Value.Trim
                Catch ex As Exception
                End Try

                If _sindicalizado = "Sí" Or _sindicalizado = "No" Then
                    cValidacion.InfoResultado = "El atributo Sindicalizado del nodo Nomina12:Receptor es Válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                ElseIf _sindicalizado = "SI" Or _sindicalizado = "NO" Or _sindicalizado = "SÍ" Then
                    cValidacion.InfoResultado = "El atributo Sindicalizado del nodo Nomina12:Receptor es Válido. Pero la forma correcta establecida por el SAT es ""Sí"" o ""No""."
                    cValidacion.Estado = _rAlerta
                    cValidacion.EstadoId = "3"
                Else
                    cValidacion.InfoResultado = "Los valores permitidos para el atributo Sindicalizado son: ""Sí"" o ""No"" ."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El atributo TipoContrato del nodo Nomina12:Receptor es opcional."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _sindicalizado = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_TipoJornada(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String)
        Dim _tipoJornada As String = ""

        Try
            With cValidacion
                .ReglaId = "341"
                .Nombre = "Validación del atributo TipoJornada del nodo Nomina12:Receptor."
                .Descripcion = "Se debe registrar la clave del tipo de contrato laboral que tiene el trabajador con su empleador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Las claves de los distintos tipos de contrato se encuentran  incluidas en el catálogo c_TipoContrato publicado en el Portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoJornada") Is Nothing Then

                Try
                    _tipoJornada = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoJornada").Value.Trim
                Catch ex As Exception
                End Try

                If ObtieneTipoJornada(_tipoJornada) Then
                    cValidacion.InfoResultado = "El atributo TipoJornada del nodo Nomina12:Receptor es Válido."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El atributo TipoJornada del nodo Nomina12:Receptor no se encuentran incluido en el catálogo c_TipoJornada publicado en el Portal del SAT."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If

            Else
                cValidacion.InfoResultado = "El atributo TipoJornada del nodo Nomina12:Receptor es opcional."
                cValidacion.Estado = _rValido
                cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            _tipoJornada = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_TipoRegimen(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _tipoRegimen As String = ""
        Dim _tipoContrato As Int16 = 0
        Dim _nuevoRegimen As Int16 = 0

        Try

            With _cValidacionContenido
                .ReglaId = "342"
                .Nombre = "Validación del atributo TipoRegimen del nodo Nomina12:Receptor."
                .Descripcion = "Se debe registrar la clave del régimen por la cual el empleador tiene contratado al trabajador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Los distintos tipos de régimen se encuentran incluidos en el catálogo c_TipoRégimen publicado en el Portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoRegimen") Is Nothing Then

                Try
                    _tipoRegimen = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoRegimen").Value.Trim
                Catch ex As Exception
                End Try

                If ObtieneTipoRegimen(_tipoRegimen) Then

                    Try
                        _tipoContrato = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("TipoContrato").Value.Trim
                    Catch ex As Exception
                    End Try

                    _nuevoRegimen = Convert.ToInt16(_tipoRegimen)

                    If _tipoContrato >= 1 AndAlso _tipoContrato <= 8 Then

                        If _nuevoRegimen >= 2 AndAlso _nuevoRegimen <= 4 Then
                            _cValidacionContenido.InfoResultado = "El atributo TipoRegimen del nodo Nomina12:Receptor es Válido."
                            _cValidacionContenido.Estado = _rValido
                            _cValidacionContenido.EstadoId = "1"
                        Else
                            _cValidacionContenido.InfoResultado = "Si el campo TipoContrato tiene una clave entre los valores 01 y 08 del catálogo TipoContrato publicado en el Portal del SAT, entonces este campo deber ser 02, 03 o 04."
                            _cValidacionContenido.Estado = _rInvalido
                            _cValidacionContenido.EstadoId = "2"
                        End If

                    ElseIf _tipoContrato >= 9 Then

                        If _nuevoRegimen >= 5 AndAlso _nuevoRegimen >= 99 Then
                            _cValidacionContenido.InfoResultado = "El atributo TipoRegimen del nodo Nomina12:Receptor es Válido."
                            _cValidacionContenido.Estado = _rValido
                            _cValidacionContenido.EstadoId = "1"
                        Else
                            _cValidacionContenido.InfoResultado = "Si el campo TipoContrato tiene un valor 09 o superior, entonces este atributo debe contener algún valor del 05 hasta el 99."
                            _cValidacionContenido.Estado = _rInvalido
                            _cValidacionContenido.EstadoId = "2"
                        End If

                    End If

                Else
                    _cValidacionContenido.InfoResultado = "El atributo TipoRegimen del nodo Nomina12:Receptor no se encuentran incluido en el catálogo c_TipoRegimen publicado en el Portal del SAT."
                    _cValidacionContenido.Estado = _rInvalido
                    _cValidacionContenido.EstadoId = "2"
                End If

            Else
                _cValidacionContenido.InfoResultado = "El atributo TipoRegimen del nodo Nomina12:Receptor es requerido."
                _cValidacionContenido.Estado = _rInvalido
                _cValidacionContenido.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _tipoRegimen = Nothing
            _tipoContrato = Nothing
            _nuevoRegimen = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_NumEmpleado(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _numEmpleado As String = ""

        Try

            With _cValidacionContenido
                .ReglaId = "343"
                .Nombre = "Validación del atributo NumEmpleado del nodo Nomina12:Receptor."
                .Descripcion = "Se debe registrar el número interno que le asigna el empleador a cada uno de sus empleados para su pronta identificación."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Puede conformarse desde 1 hasta 15 caracteres."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("NumEmpleado") Is Nothing Then

                Try
                    _numEmpleado = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("NumEmpleado").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaNumEmpleado(_numEmpleado) Then
                    _cValidacionContenido.InfoResultado = "El atributo NumEmpleado del nodo Nomina12:Receptor es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                Else
                    _cValidacionContenido.InfoResultado = "El atributo NumEmpleado del nodo Nomina12:Receptor está fuera de rago a lo establecido por el Patrón de la guía de llenado del SAT."
                    _cValidacionContenido.Estado = _rInvalido
                    _cValidacionContenido.EstadoId = "2"
                End If

            Else
                _cValidacionContenido.InfoResultado = "El atributo NumEmpleado del nodo Nomina12:Receptor es opcional."
                _cValidacionContenido.Estado = _rValido
                _cValidacionContenido.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _numEmpleado = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_Departamento(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _departamento As String = ""

        Try

            With _cValidacionContenido
                .ReglaId = "344"
                .Nombre = "Validación del atributo Departamento del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar el nombre del departamento o área a la que pertenece el trabajador a la que esta asignado."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el nombre del departamento o área a la que pertenece el trabajador a la que esta asignado.."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Departamento") Is Nothing Then

                Try
                    _departamento = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Departamento").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaNumEmpleado(_departamento) Then
                    _cValidacionContenido.InfoResultado = "El atributo Departamento del nodo Nomina12:Receptor es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                Else
                    _cValidacionContenido.InfoResultado = "El atributo Departamento del nodo Nomina12:Receptor está fuera de rago a lo establecido por el Patrón de la guía de llenado del SAT."
                    _cValidacionContenido.Estado = _rInvalido
                    _cValidacionContenido.EstadoId = "2"
                End If

            Else
                _cValidacionContenido.InfoResultado = "El atributo Departamento del nodo Nomina12:Receptor es opcional."
                _cValidacionContenido.Estado = _rValido
                _cValidacionContenido.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _departamento = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_Puesto(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _puesto As String = ""

        Try

            With _cValidacionContenido
                .ReglaId = "345"
                .Nombre = "Validación del atributo Puesto del nodo Nomina12:Receptor."
                .Descripcion = "Se debe registrar el número interno que le asigna el empleador a cada uno de sus empleados para su pronta identificación."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Puede conformarse desde 1 hasta 15 caracteres."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Puesto") Is Nothing Then

                Try
                    _puesto = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Puesto").Value.Trim
                Catch ex As Exception
                End Try

                If ValidaPuesto(_puesto) Then
                    _cValidacionContenido.InfoResultado = "El atributo Puesto del nodo Nomina12:Receptor es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                Else
                    _cValidacionContenido.InfoResultado = "El atributo Puesto del nodo Nomina12:Receptor está fuera de rago a lo establecido por el Patrón de la guía de llenado del SAT."
                    _cValidacionContenido.Estado = _rInvalido
                    _cValidacionContenido.EstadoId = "2"
                End If

            Else
                _cValidacionContenido.InfoResultado = "El atributo Puesto del nodo Nomina12:Receptor es opcional."
                _cValidacionContenido.Estado = _rValido
                _cValidacionContenido.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _puesto = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_RiesgoPuesto(ByVal _cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _riesgoPuesto As Int16 = 0

        Try

            With _cValidacion
                .ReglaId = "304"
                .Nombre = "Validación de la clave del Riesgo Puesto del trabajador."
                .Descripcion = "Valida la clave de la Clase en que deben inscribirse los patrones, de acuerdo a las actividades que desempeñan sus trabajadores, según lo previsto en el artículo 196 del Reglamento en Materia de Afiliación Clasificación de Empresas, Recaudación y Fiscalización. Catálogo publicado en el portal del SAT en internet."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Valida la clave de la Clase en que deben inscribirse los patrones, de acuerdo a las actividades que desempeñan sus trabajadores, según lo previsto en el artículo 196 del Reglamento en Materia de Afiliación Clasificación de Empresas, Recaudación y Fiscalización. Catálogo publicado en el portal del SAT en internet."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("RiesgoPuesto") Is Nothing Then

                Try
                    _riesgoPuesto = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("RiesgoPuesto").Value.Trim
                Catch ex As Exception
                End Try

                If ObtieneRiesgoPuesto(_riesgoPuesto) Then
                    _cValidacion.InfoResultado = "El atributo RiesgoPuesto del nodo Nomina12:Receptor es válido."
                    _cValidacion.Estado = _rValido
                    _cValidacion.EstadoId = "1"
                Else
                    _cValidacion.InfoResultado = "El atributo RiesgoPuesto del nodo Nomina12:Receptor está fuera de rago a lo establecido por el Patrón de la guía de llenado del SAT."
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                End If

            Else
                _cValidacion.InfoResultado = "El atributo RiesgoPuesto del nodo Nomina12:Receptor es opcional."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        Finally
            _riesgoPuesto = Nothing
        End Try

    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_PeriocidadPago(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _periocidadPago As String = ""
        Dim _tipoNomina As String = ""

        Try

            With _cValidacionContenido
                .ReglaId = "346"
                .Nombre = "Validación del atributo PeriocidadPago del nodo Nomina12:Receptor."
                .Descripcion = "Se debe registrar la clave de periodicidad de pago en que se realiza el pago del salario al empleado o trabajador asimilado."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar la clave de periodicidad de pago en que se realiza el pago del salario al empleado o trabajador asimilado."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("PeriodicidadPago") Is Nothing Then

                Try
                    _tipoNomina = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Attributes("TipoNomina").Value.Trim
                Catch ex As Exception
                End Try

                Try
                    _periocidadPago = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("PeriodicidadPago").Value.Trim
                Catch ex As Exception
                End Try



                If ObtienePeriocidadPago(_periocidadPago) Then

                    _tipoNomina = _tipoNomina.ToUpper
                    _periocidadPago = Convert.ToInt16(_periocidadPago)

                    If _tipoNomina = "O" Then

                        If _periocidadPago >= 1 And _periocidadPago <= 10 Then
                            _cValidacionContenido.InfoResultado = "El atributo PeriocidadPago del nodo Nomina12:Receptor es válido."
                            _cValidacionContenido.Estado = _rValido
                            _cValidacionContenido.EstadoId = "1"
                        Else
                            _cValidacionContenido.InfoResultado = "Cuando se clasifique la nómina como ordinaria, se debe registrar como PeriodicidadPago alguna de las siguientes claves: 01(Diario), 02(Semanal), 03(Catorcenal), 04(Quincenal), 05(Mensual), 06(Bimestral), 07(Unidad_obra), 08(Comisión), 09(Precio_alzado) o 10 (Decenal)."
                            _cValidacionContenido.Estado = _rInvalido
                            _cValidacionContenido.EstadoId = "2"
                        End If

                    ElseIf _tipoNomina = "E" Then

                        If _periocidadPago >= 99 Then
                            _cValidacionContenido.InfoResultado = "El atributo PeriocidadPago del nodo Nomina12:Receptor es válido."
                            _cValidacionContenido.Estado = _rValido
                            _cValidacionContenido.EstadoId = "1"
                        Else
                            _cValidacionContenido.InfoResultado = "si el tipo de nómina es extraordinaria, se debe registrar la clave 99 (Otra Periodicidad)."
                            _cValidacionContenido.Estado = _rInvalido
                            _cValidacionContenido.EstadoId = "2"
                        End If

                    End If

                Else
                    _cValidacionContenido.InfoResultado = "El atributo PeriocidadPago del nodo Nomina12:Receptor no se encuentra incluida en el catálogo c_PeriodicidadPago publicado en el Portal del SAT."
                    _cValidacionContenido.Estado = _rInvalido
                    _cValidacionContenido.EstadoId = "2"
                End If

            Else
                _cValidacionContenido.InfoResultado = "El atributo PeriocidadPago del nodo Nomina12:Receptor es requerido."
                _cValidacionContenido.Estado = _rInvalido
                _cValidacionContenido.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _periocidadPago = Nothing
            _tipoNomina = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_Banco(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _banco As String = ""

        Try

            With _cValidacionContenido
                .ReglaId = "347"
                .Nombre = "Validación del atributo Banco del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar la clave del banco en donde el empleador realiza el depósito de la nómina al trabajador o asimilado a salarios."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Las claves de los distintos bancos se encuentran incluidas en el catálogo c_Banco publicado en el Portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Banco") Is Nothing Then

                Try
                    _banco = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Banco").Value.Trim
                Catch ex As Exception
                End Try

                If ObtieneBanco(_banco) Then
                    _cValidacionContenido.InfoResultado = "El atributo Banco del nodo Nomina12:Receptor es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                Else
                    _cValidacionContenido.InfoResultado = "El atributo Banco del nodo Nomina12:Receptor no se encuentra incluida en el catálogo c_Banco publicado en el Portal del SAT."
                    _cValidacionContenido.Estado = _rInvalido
                    _cValidacionContenido.EstadoId = "2"
                End If

            Else
                _cValidacionContenido.InfoResultado = "El atributo Banco del nodo Nomina12:Receptor es opcional."
                _cValidacionContenido.Estado = _rValido
                _cValidacionContenido.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _banco = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_CuentaBancaria(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _cuentaBancaria As String = ""

        Try

            With _cValidacionContenido
                .ReglaId = "348"
                .Nombre = "Validación del atributo CuentaBancaria del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar la clave del banco en donde el empleador realiza el depósito de la nómina al trabajador o asimilado a salarios."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Las claves de los distintos bancos se encuentran incluidas en el catálogo c_Banco publicado en el Portal del SAT."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("CuentaBancaria") Is Nothing Then

                Try
                    _cuentaBancaria = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("CuentaBancaria").Value.Trim
                Catch ex As Exception
                End Try

                If _cuentaBancaria.Length = 18 Then

                    If _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Banco") Is Nothing Then
                        _cValidacionContenido.InfoResultado = "El atributo CuentaBancaria del nodo Nomina12:Receptor es válido."
                        _cValidacionContenido.Estado = _rValido
                        _cValidacionContenido.EstadoId = "1"
                    Else
                        _cValidacionContenido.InfoResultado = "Si el valor de este campo contiene una cuenta CLABE (18 posiciones), no debe existir el campo Banco, este dato será objeto de validación por el SAT o el proveedor de certificación de CFDI, se debe confirmar que el dígito de control es correcto."
                        _cValidacionContenido.Estado = _rInvalido
                        _cValidacionContenido.EstadoId = "2"
                    End If

                ElseIf _cuentaBancaria.Length = 16 Or _cuentaBancaria.Length = 10 Or _cuentaBancaria.Length = 11 Then

                    If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("Banco") Is Nothing Then
                        _cValidacionContenido.InfoResultado = "El atributo CuentaBancaria del nodo Nomina12:Receptor es válido."
                        _cValidacionContenido.Estado = _rValido
                        _cValidacionContenido.EstadoId = "1"
                    Else
                        _cValidacionContenido.InfoResultado = "Si el valor de este campo contiene una cuenta de tarjeta de débito (16 posiciones) o una cuenta bancaria (11 posiciones) o un número de teléfono celular (10 posiciones) debe de existir siempre el campo Banco."
                        _cValidacionContenido.Estado = _rInvalido
                        _cValidacionContenido.EstadoId = "2"
                    End If

                Else
                    _cValidacionContenido.InfoResultado = "El atributo CuentaBancaria del nodo Nomina12:Receptor es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                End If

            Else
                _cValidacionContenido.InfoResultado = "El atributo CuentaBancaria del nodo Nomina12:Receptor es opcional."
                _cValidacionContenido.Estado = _rValido
                _cValidacionContenido.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally
            _cuentaBancaria = Nothing
        End Try
    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_SalarioBaseCotApor(ByVal _cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _salarioBaseCotApor As String = ""

        Try

            With _cValidacion
                .ReglaId = "349"
                .Nombre = "Validación del atributo SalarioBaseCotApor del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar el importe de la retribución otorgada al trabajador, que se integra por los pagos hechos en efectivo por cuota diaria, gratificaciones, percepciones, alimentación, habitación, primas, comisiones, prestaciones en especie y cualquiera otra cantidad o prestación que se entregue al trabajador por su trabajo."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el importe de la retribución otorgada al trabajador, que se integra por los pagos hechos en efectivo por cuota diaria, gratificaciones, percepciones, alimentación, habitación, primas, comisiones, prestaciones en especie y cualquiera otra cantidad o prestación que se entregue al trabajador por su trabajo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("SalarioBaseCotApor") Is Nothing Then

                Try
                    _salarioBaseCotApor = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("SalarioBaseCotApor").Value.Trim
                Catch ex As Exception
                End Try

                If _salarioBaseCotApor <> "" Then
                    _cValidacion.InfoResultado = "El atributo SalarioBaseCotApor del nodo Nomina12:Receptor es válido."
                    _cValidacion.Estado = _rValido
                    _cValidacion.EstadoId = "1"
                Else
                    _cValidacion.InfoResultado = "El atributo SalarioBaseCotApor del nodo Nomina12:Receptor debe ser diferente de nulo y mayor a 0."
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                End If

            Else
                _cValidacion.InfoResultado = "El atributo SalarioBaseCotApor del nodo Nomina12:Receptor es opcional."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        Finally
            _salarioBaseCotApor = Nothing
        End Try

    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_SalarioDiarioIntegrado(ByVal _cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _salarioDiarioIntegrado As String = ""

        Try

            With _cValidacion
                .ReglaId = "350"
                .Nombre = "Validación del atributo SalarioDiarioIntegreado del nodo Nomina12:Receptor."
                .Descripcion = "Se puede registrar el importe del salario que se integra con los pagos hechos en efectivo por cuota diaria, gratificaciones, percepciones, habitación, primas, comisiones, prestaciones en especie y cualquier otra cantidad o prestación que se entregue al trabajador por su trabajo."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se puede registrar el importe del salario que se integra con los pagos hechos en efectivo por cuota diaria, gratificaciones, percepciones, habitación, primas, comisiones, prestaciones en especie y cualquier otra cantidad o prestación que se entregue al trabajador por su trabajo."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("SalarioDiarioIntegreado") Is Nothing Then

                Try
                    _salarioDiarioIntegrado = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("SalarioDiarioIntegreado").Value.Trim
                Catch ex As Exception
                End Try

                If _salarioDiarioIntegrado <> "" Then
                    _cValidacion.InfoResultado = "El atributo SalarioDiarioIntegreado del nodo Nomina12:Receptor es válido."
                    _cValidacion.Estado = _rValido
                    _cValidacion.EstadoId = "1"
                Else
                    _cValidacion.InfoResultado = "El atributo SalarioDiarioIntegreado del nodo Nomina12:Receptor debe ser diferente de nulo y mayor a 0."
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                End If

            Else
                _cValidacion.InfoResultado = "El atributo SalarioDiarioIntegreado del nodo Nomina12:Receptor es opcional."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        Finally
            _salarioDiarioIntegrado = Nothing
        End Try

    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_ClaveEntFed(ByVal _cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim _claveEntFed As String = ""

        Try

            With _cValidacion
                .ReglaId = "351"
                .Nombre = "Validación del atributo ClaveEntFed del nodo Nomina12:Receptor."
                .Descripcion = "Se debe registrar la clave de la entidad federativa en donde el trabajador prestó sus servicios al empleador."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Si el trabajador prestó servicio en distintas entidades federativas durante el período que ampara el comprobante, se deberá incluir la clave de aquella entidad en dónde prestó la mayor parte del servicio."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("ClaveEntFed") Is Nothing Then

                Try
                    _claveEntFed = _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina12).Item("Receptor", _nmsp_Nomina12).Attributes("ClaveEntFed").Value.Trim
                Catch ex As Exception
                End Try

                If ObtieneEstado(_claveEntFed) Then
                    _cValidacion.InfoResultado = "El atributo ClaveEntFed del nodo Nomina12:Receptor es válido."
                    _cValidacion.Estado = _rValido
                    _cValidacion.EstadoId = "1"
                Else
                    _cValidacion.InfoResultado = "El atributo ClaveEntFed del nodo Nomina12:Receptor no se encuentra incluida en el catálogo c_Estado publicado en el Portal del SAT."
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                End If

            Else
                _cValidacion.InfoResultado = "El atributo ClaveEntFed del nodo Nomina12:Receptor es requerido."
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        Finally
            _claveEntFed = Nothing
        End Try

    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_RfcLabora(ByVal _cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _rfcLabora As String = ""
        Dim _nodoSubContratacion As XmlNodeList

        Try

            _nodoSubContratacion = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Receptor/nomina12:SubContratacion", vManager)

            For Each nodo In _nodoSubContratacion

                _cValidacion = New ValidacionClass
                With _cValidacion
                    .ReglaId = "352"
                    .Nombre = "Validación del atributo RfcLabora del nodo Nomina12:Receptor\SubContratacion."
                    .Descripcion = "Se debe registrar el RFC de la persona o empresa que subcontrata o terceriza, es decir de la persona o empresa en donde el trabajador prestó directamente sus servicios, misma que paga a otra que es la que  funge como patrón."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Se debe registrar el RFC de la persona o empresa que subcontrata o terceriza, es decir de la persona o empresa en donde el trabajador prestó directamente sus servicios, misma que paga a otra que es la que  funge como patrón."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not nodo.Attributes("RfcLabora") Is Nothing Then

                    If ValidaRFC(nodo.Attributes("RfcLabora").Value.Trim) Then
                        _cValidacion.InfoResultado = "El atributo RfcLabora del nodo Nomina12:Receptor es válido."
                        _cValidacion.Estado = _rValido
                        _cValidacion.EstadoId = "1"
                    Else
                        _cValidacion.InfoResultado = "El atributo RfcLabora del nodo Nomina12:Receptor\SubContratacion no cumple con el Patrón establecido Portal del SAT."
                        _cValidacion.Estado = _rInvalido
                        _cValidacion.EstadoId = "2"
                    End If

                Else
                    _cValidacion.InfoResultado = "El atributo RfcLabora es requerido ya que se registro el nodo SubContratacion."
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                End If

            Next

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        Finally
            _rfcLabora = Nothing
            _nodoSubContratacion = Nothing
        End Try

    End Sub

    Sub GPO3_Valida_Nomina12_Receptor_PorcentajeTiempo(ByVal _cValidacion As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByVal vManager As XmlNamespaceManager)
        Dim _totalPorentajeTiempo As Decimal = 0
        Dim _nodoSubContratacion As XmlNodeList

        Try

            With _cValidacion
                .ReglaId = "353"
                .Nombre = "Validación del atributo PorcentajeTiempo del nodo Nomina12:Receptor\SubContratacion."
                .Descripcion = "Se debe registrar el valor del porcentaje, en decimales, del tiempo que prestó sus servicios con el RFC que lo subcontrata."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Se debe registrar el valor del porcentaje, en decimales, del tiempo que prestó sus servicios con el RFC que lo subcontrata."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                _nodoSubContratacion = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/nomina12:Nomina/nomina12:Receptor/nomina12:SubContratacion", vManager)

                For Each nodo In _nodoSubContratacion

                    _totalPorentajeTiempo += nodo.Attributes("PorcentajeTiempo").Value.Trim

                Next
            Catch ex As Exception
            End Try

            If _totalPorentajeTiempo = 100 Then
                _cValidacion.InfoResultado = "El atributo PorcentajeTiempo del nodo Nomina12:Receptor es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else
                _cValidacion.InfoResultado = "El atributo PorcentajeTiempo del nodo Nomina12:Receptor\SubContratacion. La suma de los valores de este campo, cuando el trabajador haya prestado servicios para distintas empresas, debe ser igual a 100%."
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        Finally
            _totalPorentajeTiempo = Nothing
            _nodoSubContratacion = Nothing
        End Try

    End Sub

#End Region

    Sub GPO3_ValidaPagosObjetoImp(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Pago", vManager)

                For Each pago As XmlElement In pagosList
                    For Each docto As XmlElement In pago.SelectNodes("pago20:DoctoRelacionado", vManager)
                        Dim strObjetoImp As String = Nothing
                        cValidacion = New ValidacionClass
                        With cValidacion
                            .ReglaId = "354"
                            .Nombre = "Validación del atributo ObjetoImpDR del concepto."
                            .Descripcion = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Atributo requerido para expresar si la operación comercial es objeto o no de impuesto."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        If Not docto.Attributes("ObjetoImpDR").Value Is Nothing Then
                            strObjetoImp = docto.Attributes("ObjetoImpDR").Value.Trim()
                            If GetConceptoObjetoImp(strObjetoImp) Then
                                cValidacion.InfoResultado = "El atributo ObjetoImpDR " & strObjetoImp & " es válido."
                                cValidacion.Estado = _rValido
                                cValidacion.EstadoId = "1"
                            Else
                                cValidacion.InfoResultado = "El atributo ObjetoImpDR " & strObjetoImp & " es inválida, no se encuentra en el catálogo c_ObjetoImp del SAT."
                                cValidacion.Estado = _rInvalido
                                cValidacion.EstadoId = "2"
                            End If
                        Else
                            cValidacion.InfoResultado = "El atributo ObjetoImp es requerido."
                            cValidacion.Estado = _rInvalido
                            cValidacion.EstadoId = "2"
                        End If
                    Next
                Next
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub

    Sub GPO3_ValidaPagosTotales(cValidacion As ValidacionClass, xmlDoc As XmlDocument, ns_cfd As String, nmsp_Pagos As String, _version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim pagosList As XmlNodeList

        Try
            If _version = 4.0 Then
                pagosList = xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", nmsp_Pagos).SelectNodes("pago20:Totales", vManager)

                cValidacion = New ValidacionClass
                With cValidacion
                    .ReglaId = "355"
                    .Nombre = "Validación del nodo Totales."
                    .Descripcion = "Nodo requerido para especificar el monto total de los pagos y el total de los impuestos."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Nodo requerido para especificar el monto total de los pagos y el total de los impuestos."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                If Not pagosList Is Nothing Then
                    cValidacion.InfoResultado = "El nodo Totales existe."
                    cValidacion.Estado = _rValido
                    cValidacion.EstadoId = "1"
                Else
                    cValidacion.InfoResultado = "El nodo Totales es requerido."
                    cValidacion.Estado = _rInvalido
                    cValidacion.EstadoId = "2"
                End If
            End If
        Catch ex As Exception
            cValidacion.EstadoId = "2"
            cValidacion.Estado = _rInvalido
            cValidacion.InfoResultado = _strErrorDefault
            cValidacion.InfoTecnica = ex.ToString
            cValidacion.ErrorDesc = "True"
        Finally
            pagosList = Nothing
        End Try
    End Sub

End Class