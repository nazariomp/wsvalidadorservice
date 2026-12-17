Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales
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
                .NoInvalidos = "0"
                .NoValidaciones = "0"
                .NoValidos = "0"
                ._ErrorDesc = "False"
            End With
        Catch ex As Exception
            ' Se ignora
        End Try
    End Sub

    Public Sub GPO2_ValidaEstructuraAddenda(ByVal _xmlDoc As XmlDocument, ByVal _nmsp As String, ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByRef _xmlResultado As XmlDocument)
        Dim xmlTrimed As XmlDocument
        Dim version As Decimal = 0.0
        Dim flgElementoAddenda As Boolean = False

        gNodoValidacionEstructura = _nodo
        gMostrarSoloInvalidosEstructura = _mostrarSoloInvalidos
        gxmlResultadoEstructura = _xmlResultado
        xmlTrimed = _xmlDoc
        'xmlTrimed = XMLDocumentTrim(_xmlDoc, _nmsp)
        Dim tr As New XmlTextReader(New StringReader(xmlTrimed.OuterXml))
        Dim vr As New XmlValidatingReader(tr)
        'Dim strElement As String = ""

        version = GetVersion(_xmlDoc)
        Select Case version
            Case 2.0
                vr.Schemas.Add("http://www.sat.gob.mx/cfd/2", ConfigurationManager.AppSettings("CfdV2"))
            Case 2.2
                vr.Schemas.Add("http://www.sat.gob.mx/cfd/2", ConfigurationManager.AppSettings("CfdV22"))
            Case 3.0
                vr.Schemas.Add("http://www.sat.gob.mx/cfd/3", ConfigurationManager.AppSettings("CfdV3"))
            Case 3.2
                vr.Schemas.Add("http://www.sat.gob.mx/cfd/3", ConfigurationManager.AppSettings("CfdV32"))
        End Select

        vr.Schemas.Add("http://www.sat.gob.mx/implocal", ConfigurationManager.AppSettings("impLocal"))
        vr.Schemas.Add("http://www.sat.gob.mx/donat", ConfigurationManager.AppSettings("donatarias"))
        vr.Schemas.Add("http://www.sat.gob.mx/terceros", ConfigurationManager.AppSettings("terceros"))
        vr.Schemas.Add("http://www.sat.gob.mx/psgecfd", ConfigurationManager.AppSettings("psgecfd"))
        vr.Schemas.Add("http://www.sat.gob.mx/divisas", ConfigurationManager.AppSettings("divisas"))
        vr.Schemas.Add("http://www.sat.gob.mx/ecb", ConfigurationManager.AppSettings("ecb"))
        vr.Schemas.Add("http://www.sat.gob.mx/ecc", ConfigurationManager.AppSettings("ecc"))
        vr.Schemas.Add("http://www.sat.gob.mx/detallista", ConfigurationManager.AppSettings("detallista"))
        vr.Schemas.Add("http://www.sat.gob.mx/ventavehiculos", ConfigurationManager.AppSettings("vehiculos"))
        vr.Schemas.Add("http://www.sat.gob.mx/pfic", ConfigurationManager.AppSettings("pfic"))
        vr.Schemas.Add("http://www.sat.gob.mx/TuristaPasajeroExtranjero", ConfigurationManager.AppSettings("turista"))
        vr.Schemas.Add("http://www.sat.gob.mx/leyendasFiscales", ConfigurationManager.AppSettings("leyendas"))
        vr.Schemas.Add("http://www.sat.gob.mx/psgcfdsp", ConfigurationManager.AppSettings("psgcfdsp"))
        vr.Schemas.Add("http://www.sat.gob.mx/iedu", ConfigurationManager.AppSettings("iedu"))
        vr.Schemas.Add("http://www.sat.gob.mx/nomina", ConfigurationManager.AppSettings("Nomina"))
        vr.Schemas.Add("http://www.sat.gob.mx/ventavehiculos", ConfigurationManager.AppSettings("ventavehiculos11"))
        vr.Schemas.Add("http://www.sat.gob.mx/spei", ConfigurationManager.AppSettings("spei"))
        vr.Schemas.Add("http://www.sat.gob.mx/registrofiscal", ConfigurationManager.AppSettings("CFDIRegistroFiscal"))
        vr.Schemas.Add("http://www.sat.gob.mx/pagoenespecie", ConfigurationManager.AppSettings("pagoenespecie"))
        vr.Schemas.Add("http://www.sat.gob.mx/valesdedespensa", ConfigurationManager.AppSettings("valesdedespensa"))
        vr.Schemas.Add("http://www.sat.gob.mx/consumodecombustibles", ConfigurationManager.AppSettings("consumodecombustibles"))
        vr.Schemas.Add("http://www.sat.gob.mx/aerolineas", ConfigurationManager.AppSettings("aerolineas"))
        vr.Schemas.Add("http://www.sat.gob.mx/notariospublicos", ConfigurationManager.AppSettings("notariospublicos"))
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
                .ReglaId = "202"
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
            ElseIf UCase(nodoComprobante.Prefix) = "CFDI" Then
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
        End Try
    End Sub

    Private Sub ValidationHandler(ByVal sender As Object, ByVal args As ValidationEventArgs)
        Dim strEstado As String = ""
        Dim intEstadoId As Integer = 0
        Dim EsNada As Boolean = False
        Dim cValidacionEstructura As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        Try

            With cValidacionEstructura
                .ReglaId = "201"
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
        End Try
    End Sub

    Private Sub PrintTypeInfo(ByVal vr As XmlValidatingReader)
        Dim EsValidacion As Boolean = False
        Dim cValidacionEstructura As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment
        Dim etiquetaTipo As String = ""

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
        End Try
    End Sub

End Class
