Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales
Imports System.Xml
Imports System.IO
Imports System.Xml.Schema

Class GrupoEstructura

    Private EsAddenda As Boolean = False
    Private gNodoValidacionEstructura As XmlNode
    Private gMostrarSoloInvalidosEstructura As Boolean = False
    Private gxmlResultadoEstructura As XmlDocument

    Public Sub GeneraGrupoEstructura(ByRef _cGrupoEstructura As GrupoClass)
        Try
            With _cGrupoEstructura
                .GrupoId = "2"
                .Nombre = "GRUPO DE VALIDACION DE ESTRUCTURA, ESQUEMAS Y ADDENDA"
                .Descripcion = "Contiene las validaciones que se realizan sobre la estructura, esquemas y Addendas contenidas en el comprobante."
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

    Public Sub GPO2_ValidaEstructuraAddenda(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument, ByVal version As Decimal)
        Dim xmlTrimed As XmlDocument
        'Dim version As Decimal = 0.0
        Dim flgElementoAddenda As Boolean = False

        gNodoValidacionEstructura = _nodo
        gMostrarSoloInvalidosEstructura = _mostrarSoloInvalidos
        gxmlResultadoEstructura = _xmlResultado
        xmlTrimed = _xmlDoc
        'xmlTrimed = XMLDocumentTrim(_xmlDoc, _nmsp)
        Dim tr As New XmlTextReader(New StringReader(xmlTrimed.OuterXml))
        Dim vr As New XmlValidatingReader(tr)
        'Dim strElement As String = ""
        Dim urlBase As String = ConfigurationManager.AppSettings("UrlBase")

        Select Case version
            'Case 2.0
            '    vr.Schemas.Add("http://www.sat.gob.mx/cfd/2", ConfigurationManager.AppSettings("CfdV2"))
            'Case 2.2
            '    vr.Schemas.Add("http://www.sat.gob.mx/cfd/2", ConfigurationManager.AppSettings("CfdV22"))
            'Case 3.0
            '    vr.Schemas.Add("http://www.sat.gob.mx/cfd/3", ConfigurationManager.AppSettings("CfdV3"))
            'Case 3.2
            '    vr.Schemas.Add("http://www.sat.gob.mx/cfd/3", ConfigurationManager.AppSettings("CfdV32"))
            '    vr.Schemas.Add("http://www.sat.gob.mx/TimbreFiscalDigital", ConfigurationManager.AppSettings("TimbreFiscal"))
            Case 3.3
                vr.Schemas.Add("http://www.sat.gob.mx/cfd/3", urlBase & ConfigurationManager.AppSettings("cfdV33"))
                vr.Schemas.Add("http://www.sat.gob.mx/TimbreFiscalDigital", urlBase & ConfigurationManager.AppSettings("TimbreFiscal_1_1"))
            Case 4.0
                vr.Schemas.Add("http://www.sat.gob.mx/cfd/4", urlBase & ConfigurationManager.AppSettings("cfdV40"))
                vr.Schemas.Add("http://www.sat.gob.mx/TimbreFiscalDigital", urlBase & ConfigurationManager.AppSettings("TimbreFiscal_1_1"))
        End Select

        vr.Schemas.Add("http://www.sat.gob.mx/EstadoDeCuentaCombustible", urlBase & ConfigurationManager.AppSettings("ecc11"))
        vr.Schemas.Add("http://www.sat.gob.mx/donat", urlBase & ConfigurationManager.AppSettings("donat11"))
        vr.Schemas.Add("http://www.sat.gob.mx/divisas", urlBase & ConfigurationManager.AppSettings("divisas"))
        vr.Schemas.Add("http://www.sat.gob.mx/implocal", urlBase & ConfigurationManager.AppSettings("impLocal"))
        vr.Schemas.Add("http://www.sat.gob.mx/leyendasFiscales", urlBase & ConfigurationManager.AppSettings("leyendas"))
        vr.Schemas.Add("http://www.sat.gob.mx/pfic", urlBase & ConfigurationManager.AppSettings("pfic"))
        vr.Schemas.Add("http://www.sat.gob.mx/TuristaPasajeroExtranjero", urlBase & ConfigurationManager.AppSettings("turista"))
        vr.Schemas.Add("http://www.sat.gob.mx/nomina12", urlBase & ConfigurationManager.AppSettings("nomina12"))
        vr.Schemas.Add("http://www.sat.gob.mx/registrofiscal", urlBase & ConfigurationManager.AppSettings("cfdiregistrofiscal"))
        vr.Schemas.Add("http://www.sat.gob.mx/pagoenespecie", urlBase & ConfigurationManager.AppSettings("pagoenespecie"))
        vr.Schemas.Add("http://www.sat.gob.mx/aerolineas", urlBase & ConfigurationManager.AppSettings("aerolineas"))
        vr.Schemas.Add("http://www.sat.gob.mx/valesdedespensa", urlBase & ConfigurationManager.AppSettings("valesdedespensa"))
        vr.Schemas.Add("http://www.sat.gob.mx/consumodecombustibles", urlBase & ConfigurationManager.AppSettings("consumodecombustibles"))
        vr.Schemas.Add("http://www.sat.gob.mx/notariospublicos", urlBase & ConfigurationManager.AppSettings("notariospublicos"))
        vr.Schemas.Add("http://www.sat.gob.mx/ventavehiculos", urlBase & ConfigurationManager.AppSettings("ventavehiculos"))
        vr.Schemas.Add("http://www.sat.gob.mx/servicioparcialconstruccion", urlBase & ConfigurationManager.AppSettings("servicioparcialconstruccion"))
        vr.Schemas.Add("http://www.sat.gob.mx/renovacionysustitucionvehiculos", urlBase & ConfigurationManager.AppSettings("renovacionysustitucionvehiculos"))
        vr.Schemas.Add("http://www.sat.gob.mx/certificadodestruccion", urlBase & ConfigurationManager.AppSettings("certificadodedestruccion"))
        vr.Schemas.Add("http://www.sat.gob.mx/arteantiguedades", urlBase & ConfigurationManager.AppSettings("obrasarteantiguedades"))
        vr.Schemas.Add("http://www.sat.gob.mx/ComercioExterior11", urlBase & ConfigurationManager.AppSettings("ComercioExterior11"))
        vr.Schemas.Add("http://www.sat.gob.mx/ine", urlBase & ConfigurationManager.AppSettings("ine11"))
        vr.Schemas.Add("http://www.sat.gob.mx/iedu", urlBase & ConfigurationManager.AppSettings("iedu"))
        vr.Schemas.Add("http://www.sat.gob.mx/ventavehiculos", urlBase & ConfigurationManager.AppSettings("ventavehiculos11"))
        vr.Schemas.Add("http://www.sat.gob.mx/terceros", urlBase & ConfigurationManager.AppSettings("terceros11"))
        vr.Schemas.Add("http://www.sat.gob.mx/Pagos", urlBase & ConfigurationManager.AppSettings("pagos10"))
        vr.Schemas.Add("http://www.sat.gob.mx/detallista", urlBase & ConfigurationManager.AppSettings("detallista"))
        vr.Schemas.Add("http://www.sat.gob.mx/EstadoDeCuentaCombustible12", urlBase & ConfigurationManager.AppSettings("ecc12"))
        vr.Schemas.Add("http://www.sat.gob.mx/ConsumoDeCombustibles11", urlBase & ConfigurationManager.AppSettings("consumodeCombustibles11"))
        vr.Schemas.Add("http://www.sat.gob.mx/GastosHidrocarburos10", urlBase & ConfigurationManager.AppSettings("GastosHidrocarburos10"))
        vr.Schemas.Add("http://www.sat.gob.mx/CartaPorte", urlBase & ConfigurationManager.AppSettings("CartaPorte"))
        vr.Schemas.Add("http://www.sat.gob.mx/CartaPorte20", urlBase & ConfigurationManager.AppSettings("CartaPorte20"))

        vr.Schemas.Add("http://www.sat.gob.mx/CartaPorte30", urlBase & ConfigurationManager.AppSettings("CartaPorte30"))
        vr.Schemas.Add("http://www.sat.gob.mx/CartaPorte31", urlBase & ConfigurationManager.AppSettings("CartaPorte31"))
        vr.Schemas.Add("http://www.sat.gob.mx/ComercioExterior20", urlBase & ConfigurationManager.AppSettings("ComercioExterior20"))
        vr.Schemas.Add("http://www.sat.gob.mx/Pagos20", urlBase & ConfigurationManager.AppSettings("Pagos20"))

        vr.ValidationType = ValidationType.Schema

        AddHandler vr.ValidationEventHandler, AddressOf ValidationHandler

        While vr.Read()
            'strElement = vr.LocalName
            '   Verifica si namespace corresponde a un comprobante o addenda.

            If vr.NodeType = XmlNodeType.Element AndAlso vr.Name = "Addenda" Then
                flgElementoAddenda = True
            End If

            If vr.NodeType = XmlNodeType.EndElement AndAlso vr.Name = "Addenda" Then
                flgElementoAddenda = False
            End If

            If flgElementoAddenda = False Then
                If vr.NamespaceURI = _nmsp Then
                    EsAddenda = False
                ElseIf vr.NamespaceURI = "" Then
                    EsAddenda = False
                Else
                    EsAddenda = True
                End If
            Else
                EsAddenda = True
            End If

            While vr.MoveToNextAttribute
                PrintTypeInfo(vr)
            End While

        End While

    End Sub

    Public Sub GPO2_ValidaPrefijoCFDI(ByRef _cValidacionEstructura As ValidacionClass, ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String)
        Dim nodoComprobante As XmlNode

        Try

            With _cValidacionEstructura
                .ReglaId = "201"
                .Nombre = "Validación de prefijo para CFDI"
                .Descripcion = "Valida que el comprobante cuente con el prefijo cfdi el cual es obligatorio."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El prefijo cfdi es requerido para los elementos de un comprobante CFDI."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Try
                nodoComprobante = _xmlDoc("Comprobante", _nmsp)
            Catch ex As Exception
                nodoComprobante = Nothing
            End Try

            If nodoComprobante Is Nothing Then
                _cValidacionEstructura.InfoResultado = "El comprobante no cuenta con el prefijo 'cfdi' para cada uno de los elementos que lo conforman."
                _cValidacionEstructura.EstadoId = "2"
                _cValidacionEstructura.Estado = _rInvalido
            elseIf UCase(nodoComprobante.Prefix) = "CFDI" Then
            _cValidacionEstructura.InfoResultado = "El comprobante cuenta con el prefijo 'cfdi'."
            _cValidacionEstructura.EstadoId = "1"
            _cValidacionEstructura.Estado = _rValido
            Else
            _cValidacionEstructura.InfoResultado = "El comprobante no cuenta con el prefijo 'cfdi' para cada uno de los elementos que lo conforman."
            _cValidacionEstructura.EstadoId = "2"
            _cValidacionEstructura.Estado = _rInvalido
            End If
        Catch ex As Exception
            _cValidacionEstructura.ErrorDesc = "True"
            _cValidacionEstructura.EstadoId = "3"
            _cValidacionEstructura.Estado = _rAlerta
            _cValidacionEstructura.InfoResultado = _strErrorDefault
            _cValidacionEstructura.InfoTecnica = ex.ToString
        Finally
            nodoComprobante = Nothing
        End Try
    End Sub

    Private Sub ValidationHandler(ByVal sender As Object, ByVal args As ValidationEventArgs)
        Dim cValidacionEstructura As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        Try

            With cValidacionEstructura
                .ReglaId = "202"
                .Nombre = "Validación de Estructura, Esquema y Addenda"
                .Descripcion = "Valida que la estructura, esquema y addenda cumplan con las especificaciones del Anexo 20."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Para que un comprobante sea válido debe cumplir con las especificaciones de estructura, esquema y addeda del Anexo 20."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If sender IsNot Nothing Then
                cValidacionEstructura.Nombre = sender.name.ToString.Replace("Comprobante", "Esquema")

                If EsAddenda Then
                    cValidacionEstructura.Estado = _rAlerta
                    cValidacionEstructura.EstadoId = "3"
                    cValidacionEstructura.InfoResultado = "El atributo no es válido, aunque puede ser ignorado debido a que forma parte de la Addenda (opcional)."
                Else
                    If args.Severity = XmlSeverityType.Error Then
                        cValidacionEstructura.Estado = _rAlerta
                        cValidacionEstructura.EstadoId = "3"
                        'cValidacionEstructura.ErrorDesc = "True"
                        cValidacionEstructura.InfoResultado = "El atributo no es válido."
                        cValidacionEstructura.InfoTecnica = args.Message
                    ElseIf args.Severity = XmlSeverityType.Warning Then
                        cValidacionEstructura.Estado = _rAlerta
                        cValidacionEstructura.EstadoId = "3"
                        cValidacionEstructura.InfoResultado = "El atributo no es válido, aunque puede ser ignorado debido a que forma parte de la Addenda (opcional)."
                    End If
                End If
            Else
                'Is Nothing = True
                If Not sender Is Nothing Then
                    cValidacionEstructura.Nombre = sender.name.ToString.Replace("Comprobante", "Esquema")
                Else
                    cValidacionEstructura.Nombre = "Validación de esquema"
                End If

                'cValidacionEstructura.ErrorDesc = "True"
                If EsAddenda Then
                    cValidacionEstructura.Estado = _rAlerta
                    cValidacionEstructura.EstadoId = "3"
                    cValidacionEstructura.InfoResultado = "El atributo no es válido, aunque puede ser ignorado debido a que forma parte de la Addenda (opcional)."
                Else
                    cValidacionEstructura.Estado = _rAlerta
                    cValidacionEstructura.EstadoId = "3"
                    cValidacionEstructura.InfoResultado = "El atributo no es válido."
                End If

                If Not sender Is Nothing Then
                    cValidacionEstructura.InfoTecnica = "El attibuto a validar se encuentra vacío."
                Else
                    cValidacionEstructura.InfoTecnica = args.Message
                End If

            End If

        Catch ex As Exception
            cValidacionEstructura.EstadoId = "3"
            cValidacionEstructura.Estado = _rAlerta
            cValidacionEstructura.InfoResultado = _strErrorDefault
            cValidacionEstructura.InfoTecnica = ex.ToString
            cValidacionEstructura.ErrorDesc = "True"
        Finally
            AgregaValidacionAPadre(gMostrarSoloInvalidosEstructura, cValidacionEstructura, gxmlResultadoEstructura, nodoValidacion, gNodoValidacionEstructura)
            ContabilizaValidacionGrupo(gNodoValidacionEstructura.ChildNodes(0), cValidacionEstructura.EstadoId)
            cValidacionEstructura = Nothing
            nodoValidacion = Nothing
        End Try
    End Sub

    Private Sub PrintTypeInfo(ByVal vr As XmlValidatingReader)
        Dim cValidacionEstructura As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment
        Dim etiquetaTipo As String = ""

        Try
            With cValidacionEstructura
                .ReglaId = "203"
                .Nombre = "Validación de Estructura, Esquema y Addenda"
                .Descripcion = "Valida que la estructura, esquema y addenda cumplan con las especificaciones del Anexo 20."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "Para que un comprobante sea válido debe cumplir con las especificaciones de estructura, esquema y addeda del Anexo 20."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            Select Case vr.NodeType
                Case XmlNodeType.Attribute
                    etiquetaTipo = "atributo"
                Case XmlNodeType.Element
                    etiquetaTipo = "elemento"
                Case Else
                    etiquetaTipo = "nodo"
            End Select

            cValidacionEstructura.Nombre = String.Format("Validación de " & ReplaceChars(etiquetaTipo) & " '{0}'.", ReplaceChars(vr.Name))
            cValidacionEstructura.Estado = "Válido"
            cValidacionEstructura.EstadoId = "1"
            cValidacionEstructura.InfoResultado = "El " & ReplaceChars(etiquetaTipo) & " " & ReplaceChars(vr.Name) & " con valor = " & ReplaceChars(vr.Value) & " es válido."

        Catch ex As Exception
            cValidacionEstructura.EstadoId = "3"
            cValidacionEstructura.Estado = _rAlerta
            cValidacionEstructura.InfoResultado = _strErrorDefault
            cValidacionEstructura.InfoTecnica = ex.ToString
            cValidacionEstructura.ErrorDesc = "True"
        Finally
            AgregaValidacionAPadre(gMostrarSoloInvalidosEstructura, cValidacionEstructura, gxmlResultadoEstructura, nodoValidacion, gNodoValidacionEstructura)
            ContabilizaValidacionGrupo(gNodoValidacionEstructura.ChildNodes(0), cValidacionEstructura.EstadoId)
            cValidacionEstructura = Nothing
            nodoValidacion = Nothing
            etiquetaTipo = Nothing
        End Try
    End Sub

    Sub GPO2_ValidaNodo_Conceptos_Impuestos(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, _vManager As XmlNamespaceManager)

        Try

            With _cValidacion
                .ReglaId = "204"
                .Nombre = "Validación de nodo Impuestos del nodo Padre Concepto."
                .Descripcion = "El nodo Impuestos del nodo Padre Concepto no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El nodo Impuestos del nodo Padre Concepto no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Item("Impuestos", _ns_cfd) Is Nothing Then
                _cValidacion.InfoResultado = "El nodo Impuestos del nodo padre Concepto es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else
                _cValidacion.InfoResultado = "El nodo Impuestos del nodo padre Concepto es inválido. Este nodo no debe existir"
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO2_ValidaRelacionadosyIdDocumentos(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, _vManager As XmlNamespaceManager)
        Dim varCfdiRelacionados As XmlNodeList
        Dim varDoctoRelacionados As XmlNodeList
        Dim uuid As String = ""
        Dim idDocumento As String = ""
        Dim uuidcoumentos As String = ""

        Try

            If Not _xmlDoc("Comprobante", _ns_cfd).Item("CfdiRelacinados") Is Nothing Then
                _cValidacion.InfoResultado = "Si no existe el nodo Cfdi Relacionados es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else

                varCfdiRelacionados = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:CfdiRelacionados/cfdi:CfdiRelacionado", _vManager)

                For Each _relacionado In varCfdiRelacionados

                    uuid = _relacionado.Attributes("UUID").Value.Trim.ToUpper

                    If _version = 4.0 Then
                        varDoctoRelacionados = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/pago20:Pagos/pago20:Pago/pago20:DoctoRelacionado", _vManager)

                    ElseIf _version = 3.3 Then
                        varDoctoRelacionados = _xmlDoc.SelectNodes("/cfdi:Comprobante/cfdi:Complemento/pago10:Pagos/pago10:Pago/pago10:DoctoRelacionado", _vManager)
                    End If

                    For Each _idDocumento In varDoctoRelacionados
                        With _cValidacion
                            .ReglaId = "205"
                            .Nombre = "Validación de Estructura, Esquema y Addenda"
                            .Descripcion = "Valida que la estructura, esquema del complemento de pagos."
                            .BaseFundamento = _FundamentoDefault
                            .Fundamento = "Valida que los Cdfi Relacionados no sean los mismos que se capturan en el atriburo IdDocumento del nodo DoctoRelacionado."
                            .Estado = "Sin Validar"
                            .EstadoId = "0"
                            .InfoTecnica = ""
                            .InfoResultado = ""
                            .ErrorDesc = "False"
                        End With

                        idDocumento = _idDocumento.Attributes("IdDocumento").Value.Trim.ToUpper

                        If uuid = idDocumento Then
                            If uuidcoumentos = "" Then
                                uuidcoumentos = uuid
                            Else
                                uuidcoumentos = uuidcoumentos & ", " & uuid
                            End If
                        End If

                    Next

                Next

                If uuidcoumentos <> "" Then
                    _cValidacion.InfoResultado = "Este documento está sustituyendo a otro documento por lo que está usando CFDI(s) relacionados. El (los) UUID(s): " & uuidcoumentos & " del nodo CfdiRelacionados se repite(n) en el bloque de documentos relacionados del complemento de pago del nodo DoctoRelacionado."
                    _cValidacion.Estado = _rInvalido
                    _cValidacion.EstadoId = "2"
                Else
                    _cValidacion.InfoResultado = "Si no existe el nodo Cfdi Relacionados es válido."
                    _cValidacion.Estado = _rValido
                    _cValidacion.EstadoId = "1"
                End If

            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        Finally
            varCfdiRelacionados = Nothing
            uuidcoumentos = Nothing
            uuid = Nothing
            idDocumento = Nothing
            varDoctoRelacionados = Nothing
        End Try
    End Sub

    Sub GPO2_ValidaNodo_Conceptos_InformacionAduanera(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, _vManager As XmlNamespaceManager)

        Try

            With _cValidacion
                .ReglaId = "206"
                .Nombre = "Validación de nodo InformacionAduanera del nodo Padre Concepto."
                .Descripcion = "El nodo InformacionAduanera del nodo Padre Concepto no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El nodo InformacionAduanera del nodo Padre Concepto no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Item("InformacionAduanera", _ns_cfd) Is Nothing Then
                _cValidacion.InfoResultado = "El nodo InformacionAduanera del nodo padre Concepto es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else
                _cValidacion.InfoResultado = "El nodo InformacionAduanera del nodo padre Concepto es inválido. Este nodo no debe existir"
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO2_ValidaNodo_Conceptos_CuentaPredial(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, _vManager As XmlNamespaceManager)

        Try

            With _cValidacion
                .ReglaId = "207"
                .Nombre = "Validación de nodo CuentaPredial del nodo Padre Concepto."
                .Descripcion = "El nodo CuentaPredial del nodo Padre Concepto no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El nodo CuentaPredial del nodo Padre Concepto no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Item("CuentaPredial", _ns_cfd) Is Nothing Then
                _cValidacion.InfoResultado = "El nodo CuentaPredial del nodo padre Concepto es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else
                _cValidacion.InfoResultado = "El nodo CuentaPredial del nodo padre Concepto es inválido. Este nodo no debe existir"
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO2_ValidaNodo_Conceptos_ComplementoConcepto(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, _vManager As XmlNamespaceManager)

        Try

            With _cValidacion
                .ReglaId = "208"
                .Nombre = "Validación de nodo ComplementoConcepto del nodo Padre Concepto."
                .Descripcion = "El nodo ComplementoConcepto del nodo Padre Concepto no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El nodo ComplementoConcepto del nodo Padre Concepto no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Item("ComplementoConcepto", _ns_cfd) Is Nothing Then
                _cValidacion.InfoResultado = "El nodo ComplementoConcepto del nodo padre Concepto es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else
                _cValidacion.InfoResultado = "El nodo ComplementoConcepto del nodo padre Concepto es inválido. Este nodo no debe existir"
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO2_ValidaNodo_Conceptos_Parte(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, _vManager As XmlNamespaceManager)

        Try

            With _cValidacion
                .ReglaId = "209"
                .Nombre = "Validación de nodo Parte del nodo Padre Concepto."
                .Descripcion = "El nodo Parte del nodo Padre Concepto no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El nodo Parte del nodo Padre Concepto no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _ns_cfd).Item("Conceptos", _ns_cfd).Item("Concepto", _ns_cfd).Item("Parte", _ns_cfd) Is Nothing Then
                _cValidacion.InfoResultado = "El nodo Parte del nodo padre Concepto es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else
                _cValidacion.InfoResultado = "El nodo Parte del nodo padre Concepto es inválido. Este nodo no debe existir"
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        End Try
    End Sub

    Sub GPO2_ValidaNodo_Impuestos(_cValidacion As ValidacionClass, _xmlDoc As XmlDocument, _ns_cfd As String, _version As Decimal, _vManager As XmlNamespaceManager)

        Try

            With _cValidacion
                .ReglaId = "210"
                .Nombre = "Validación de nodo Padre Impuestos."
                .Descripcion = "El nodo padre Impuestos no debe existir."
                .BaseFundamento = _FundamentoDefault
                .Fundamento = "El nodo padre Impuestos no debe existir."
                .Estado = "Sin Validar"
                .EstadoId = "0"
                .InfoTecnica = ""
                .InfoResultado = ""
                .ErrorDesc = "False"
            End With

            If _xmlDoc("Comprobante", _ns_cfd).Item("Impuestos", _ns_cfd) Is Nothing Then
                _cValidacion.InfoResultado = "El nodo padre Impuestos es válido."
                _cValidacion.Estado = _rValido
                _cValidacion.EstadoId = "1"
            Else
                _cValidacion.InfoResultado = "El nodo padre Impuestos es inválido. Este nodo no debe existir"
                _cValidacion.Estado = _rInvalido
                _cValidacion.EstadoId = "2"
            End If

        Catch ex As Exception
            _cValidacion.EstadoId = "3"
            _cValidacion.Estado = _rAlerta
            _cValidacion.InfoResultado = _strErrorDefault
            _cValidacion.InfoTecnica = ex.ToString
            _cValidacion.ErrorDesc = "True"
        End Try
    End Sub

End Class
