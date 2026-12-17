Imports System.Xml
Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales

Class GrupoContenido

    Private _nmsp_Nomina As String = "http://www.sat.gob.mx/nomina"

    Public Sub GeneraGrupoContenido(ByRef _cGrupoSAT As GrupoClass)
        Try
            With _cGrupoSAT
                .GrupoId = "3"
                .Nombre = "GRUPO DE VALIDACION DE CONTENIDO"
                .Descripcion = "Abarca las validaciones que se realizan sobre el contenido del comprobante."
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
                    _cValidacionContenido.InfoResultado = "Se encontró un espacio en blanco al inicio del atributo " & atributo.Name & "."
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
        Catch ex As Exception
            _cValidacionContenido.EstadoId = "3"
            _cValidacionContenido.Estado = _rAlerta
            _cValidacionContenido.InfoResultado = _strErrorDefault
            _cValidacionContenido.InfoTecnica = ex.ToString
            _cValidacionContenido.ErrorDesc = "True"
        Finally

        End Try
    End Sub

    Public Sub GPO3_ValidaTipoRegimenEmpleado(ByRef _cValidacionContenido As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)

        Dim strResultado As String = "", _
            blnNomina As Boolean = False, _
            strClave As String = ""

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

            If blnNomina = True Then

                With _cValidacionContenido
                    .ReglaId = "303"
                    .Nombre = "Validación de la clave del régimen por el cual se tiene contratado al trabajador."
                    .Descripcion = "Valida la clave del régimen por el cual se tiene contratado al trabajador, conforme al catálogo publicado en el portal del SAT en internet."
                    .BaseFundamento = _FundamentoDefault
                    .Fundamento = "Valida la clave del régimen por el cual se tiene contratado al trabajador, conforme al catálogo publicado en el portal del SAT en internet."
                    .Estado = "Sin Validar"
                    .EstadoId = "0"
                    .InfoTecnica = ""
                    .InfoResultado = ""
                    .ErrorDesc = "False"
                End With

                ''Se establece el valor a buscar
                Try
                    strClave = CInt(_xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Attributes("TipoRegimen").Value.ToString.Trim)
                Catch ex As Exception
                    strClave = ""
                End Try

                If strClave <> "" Then
                    strResultado = ObtieneTipoRegimenEmpleado(strClave)
                Else
                    strResultado = ""
                End If

                If strResultado = "" Then
                    _cValidacionContenido.InfoResultado = "No se encontró la clave del régimen por el cual se tiene contratado al trabajador."
                    _cValidacionContenido.Estado = _rAlerta
                    _cValidacionContenido.EstadoId = "3"
                Else
                    _cValidacionContenido.InfoResultado = "El contenido del atributo TipoRegimen es válido."
                    _cValidacionContenido.Estado = _rValido
                    _cValidacionContenido.EstadoId = "1"
                End If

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

    Public Sub GPO3_ValidaBanco(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

        Dim strResultado As String = "", _
            blnNomina As Boolean = False, _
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
                    .ReglaId = "304"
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

                strResultado = ObtieneBanco(strClave)

                If strResultado = "" Then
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
            strResultado = Nothing
            blnNomina = Nothing
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO3_ValidaRiesgoPuesto(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

        Dim strResultado As String = "", _
            blnNomina As Boolean = False, _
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
                strClave = CInt(_xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Attributes("RiesgoPuesto").Value.ToString.Trim)
            Catch ex As Exception
                strClave = ""
            End Try

            If blnNomina = True And strClave <> "" Then

                _cValidacionContenido = New ValidacionClass
                With _cValidacionContenido
                    .ReglaId = "305"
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

                strResultado = ObtieneRiesgoPuesto(strClave)

                If strResultado = "" Then
                    _cValidacionContenido.InfoResultado = "No se encontró la clave del Riesgo Puesto por el cual se tiene contratado al trabajador."
                    _cValidacionContenido.Estado = _rAlerta
                    _cValidacionContenido.EstadoId = "3"
                Else
                    _cValidacionContenido.InfoResultado = "El contenido del atributo RiesgoPuesto es válido."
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
            strResultado = Nothing
            blnNomina = Nothing
            strClave = Nothing
        End Try
    End Sub

    Public Sub GPO3_ValidaTipoPercepcion(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

        Dim strResultado As String = "", _
            blnNomina As Boolean = False, _
            strClave As String = "", _
            _cValidacionContenido As ValidacionClass, _
            nodoValidacion As XmlDocumentFragment

        Try

            ''Se busca si existe el Nodo de Nomina Percepciones
            Try
                If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Percepciones", _nmsp_Nomina) Is Nothing Then
                    blnNomina = True
                Else
                    blnNomina = False
                End If
            Catch ex As Exception
                blnNomina = False
            End Try


            If blnNomina = True Then

                For Each _concepto As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Percepciones", _nmsp_Nomina).ChildNodes

                    _cValidacionContenido = New ValidacionClass
                    With _cValidacionContenido
                        .ReglaId = "306"
                        .Nombre = "Validación de clave de la percepción."
                        .Descripcion = "Valida la clave agrupadora. Clasifica la percepción conforme al catálogo publicado en el portal del SAT en internet."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Valida la clave agrupadora. Clasifica la percepción conforme al catálogo publicado en el portal del SAT en internet."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    Try
                        strClave = _concepto.Attributes("TipoPercepcion").Value.ToString.Trim
                    Catch ex As Exception
                        strClave = ""
                    End Try

                    strResultado = ObtieneTipoPercepcion(strClave)

                    If strResultado = "" Then
                        _cValidacionContenido.InfoResultado = String.Format("No se encontró la clave {0} de Tipo Percepción.", strClave)
                        _cValidacionContenido.Estado = _rAlerta
                        _cValidacionContenido.EstadoId = "3"
                    Else
                        _cValidacionContenido.InfoResultado = "El contenido del atributo TipoPercepcion es válido."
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
                        .ReglaId = "307"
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

    Public Sub GPO3_ValidaTipoIncapacidad(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)

        Dim strResultado As String = "", _
            blnNomina As Boolean = False, _
            strClave As String = "", _
            _cValidacionContenido As ValidacionClass, _
            nodoValidacion As XmlDocumentFragment

        Try

            ''Se busca si existe el Nodo de Nomina Incapacidad
            Try
                If Not _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Incapacidades", _nmsp_Nomina) Is Nothing Then
                    blnNomina = True
                Else
                    blnNomina = False
                End If
            Catch ex As Exception
                blnNomina = False
            End Try


            If blnNomina = True Then

                For Each _concepto As XmlNode In _xmlDoc("Comprobante", _nmsp).Item("Complemento", _nmsp).Item("Nomina", _nmsp_Nomina).Item("Incapacidades", _nmsp_Nomina).ChildNodes

                    _cValidacionContenido = New ValidacionClass
                    With _cValidacionContenido
                        .ReglaId = "308"
                        .Nombre = "Validación de clave de la razón de la incapacidad."
                        .Descripcion = "Valida la razón de la incapacidad, Catálogo publicado en el portal del SAT en internet."
                        .BaseFundamento = _FundamentoDefault
                        .Fundamento = "Valida la razón de la incapacidad, Catálogo publicado en el portal del SAT en internet."
                        .Estado = "Sin Validar"
                        .EstadoId = "0"
                        .InfoTecnica = ""
                        .InfoResultado = ""
                        .ErrorDesc = "False"
                    End With

                    ''Se establece el valor a buscar
                    Try
                        strClave = CInt(_concepto.Attributes("TipoIncapacidad").Value.ToString.Trim)
                    Catch ex As Exception
                        strClave = ""
                    End Try

                    If strClave <> "" Then
                        strResultado = ObtieneTipoIncapacidad(strClave)
                    Else
                        strResultado = ""
                    End If

                    If strResultado = "" Then
                        _cValidacionContenido.InfoResultado = String.Format("No se encontró la clave {0} de Tipo Incapacidad.", strClave)
                        _cValidacionContenido.Estado = _rAlerta
                        _cValidacionContenido.EstadoId = "3"
                    Else
                        _cValidacionContenido.InfoResultado = "El contenido del atributo TipoIncapacidad es válido."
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

End Class
