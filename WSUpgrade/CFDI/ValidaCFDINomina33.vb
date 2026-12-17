Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales
Imports System.Xml

Public Class ValidaCFDINomina33

    Private ns_cfd As String = nmsp3
    Private pathCertifidado As String = ""
    Private xmlDoc As XmlDocument
    Private xmlResultado As XmlDocument = New XmlDocument
    Private gValidacionSAT As New GrupoSAT
    Private gValidacionEstructura As New GrupoEstructura
    Private gValidacionContenido As New GrupoContenido
    Private gValidacionFormulas As New GrupoFormulas
    Private gValidacionOtros As New GrupoOtros
    Private gValidacionEstatus As New GrupoEstatus
    Private _ns_Nomina12 As String = "http://www.sat.gob.mx/nomina12"

    Public Function ValidaComprobante(ByVal _xmlDoc As XmlDocument, ByVal mapPath As String, ByVal _mostrarSoloInvalidos As Boolean, ByVal _flagValidaSello As Boolean, ByVal tipoComprobante As String, ByVal version As Decimal) As String

        Dim resultado As String = ""
        Dim cResultado As New ResultadoClass
        Dim cEncabezado As New EncabezadoClass
        Dim cGrupoSAT As New GrupoClass
        Dim cGrupoEstructura As New GrupoClass
        Dim cGrupoContenido As New GrupoClass
        Dim cGrupoFormulas As New GrupoClass
        Dim cGrupoOtros As New GrupoClass
        Dim cGrupoEstatus As New GrupoClass
        Dim nodo As XmlDocumentFragment
        Dim _guid As Guid

        Dim varManager As XmlNamespaceManager = New XmlNamespaceManager(_xmlDoc.NameTable)
        varManager.AddNamespace("cfdi", "http://www.sat.gob.mx/cfd/3")
        varManager.AddNamespace("tfd", "http://www.sat.gob.mx/TimbreFiscalDigital")
        varManager.AddNamespace("implocal", "http://www.sat.gob.mx/implocal")
        varManager.AddNamespace("nomina12", "http://www.sat.gob.mx/nomina12")

        Try

            pathCertifidado = mapPath
            xmlDoc = _xmlDoc

            xmlDoc.InnerXml = Replace(xmlDoc.InnerXml, vbLf, Nothing)

            '   Inicializa el Elemento de Resultado
            _guid = Guid.NewGuid
            cResultado.NIV = _guid.ToString
            cResultado.FechaValidacion = Now.ToString
            xmlResultado = cResultado.ToXML

            '   Agrega el Encabezado
            GeneraEncabezado(cEncabezado, xmlDoc, ns_cfd)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = Replace(cEncabezado.ToXML, "&", "&amp;")
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO SAT
            gValidacionSAT.GeneraGrupoSAT(cGrupoSAT)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoSAT.ToXML
            AplicaReglasValidacionSAT(nodo, _mostrarSoloInvalidos, version, tipoComprobante, varManager)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO ESTRUCTURA, ESQUEMA Y ADDENDA
            gValidacionEstructura.GeneraGrupoEstructura(cGrupoEstructura)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoEstructura.ToXML
            AplicaReglasValidacionEstructuraYAddenda(nodo, _mostrarSoloInvalidos, version)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO CONTENIDO
            gValidacionContenido.GeneraGrupoContenido(cGrupoContenido)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoContenido.ToXML
            AplicaReglasValidacionContenido(nodo, _mostrarSoloInvalidos, version, tipoComprobante, varManager)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO FORMULAS
            gValidacionFormulas.GeneraGrupoFormulas(cGrupoFormulas)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoFormulas.ToXML
            AplicaReglasValidacionFormulas(nodo, _mostrarSoloInvalidos, version, tipoComprobante, varManager)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   OTROS
            gValidacionOtros.GeneraGrupoOtros(cGrupoOtros)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoOtros.ToXML
            'AplicaReglasValidacionOtros(nodo, _mostrarSoloInvalidos, version, tipoComprobante, varManager)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '  ESTATUS SAT
            gValidacionEstatus.GeneraGrupoEstatusSAT(cGrupoEstatus)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoEstatus.ToXML
            AplicaReglasValidacionEstatus(nodo, _mostrarSoloInvalidos, version)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   RECALCULA TOTALES
            CalculaResultadoValidacion(xmlResultado.SelectSingleNode("Resultado"))
            resultado = xmlResultado.OuterXml
        Catch ex As Exception
            resultado = ex.Message
        Finally
            cResultado = Nothing
            cEncabezado = Nothing
            cGrupoSAT = Nothing
            cGrupoEstructura = Nothing
            cGrupoContenido = Nothing
            cGrupoFormulas = Nothing
            cGrupoOtros = Nothing
            cGrupoEstatus = Nothing
            nodo = Nothing
            _guid = Nothing
            varManager = Nothing
        End Try
        Return resultado
    End Function

    'listo
    Private Sub AplicaReglasValidacionSAT(ByVal _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal _version As Decimal, ByVal _tipoComprobante As String, ByRef varManager As XmlNamespaceManager)
        Dim cValidacion As ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment
        Dim _flgExisteCertificado As Boolean = False,
            _flgRelacion As Boolean = False

        '///////////INICIA NOMINA///////////

        'NODO COMPROBANTE

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Comprobante_Nomina_Serie(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Comprobante_Nomina_Folio(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Version por Fecha de Comprobante
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaVersionPorFecha(cValidacion, xmlDoc, ns_cfd, _version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Encriptación del Sello Digital
        'cValidacion = New ValidacionClass
        'gValidacionSAT.GPO1_ValidaEncriptacionSello(cValidacion, xmlDoc, ns_cfd, pathCertifidado, _version)
        'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de FormaPago de Comprobante
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaFormaPago(cValidacion, xmlDoc, ns_cfd, _version, _tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de No. de Certificado
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaNumeroDeCertificado(cValidacion, xmlDoc, ns_cfd, _version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Validacion de Certificado
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaContenidoCertificado(cValidacion, xmlDoc, ns_cfd, pathCertifidado, _flgExisteCertificado, _version)
        If _flgExisteCertificado Then
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        End If

        '   Validacion de CondicionesDePago
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Comprobante_Nomina_CondicionesDePago(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de MetodoDePago
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Comprobante_Nomina_MetodoPago(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de LugarExpedicion
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaLugarExpedicion(cValidacion, xmlDoc, ns_cfd, _version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Validacion de Confirmacion
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Comprobante_Nomina_Confirmacion(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'NODO CFDI RELACIONADOS

        If Not xmlDoc("Comprobante", ns_cfd).Item("CfdiRelacionados", ns_cfd) Is Nothing Then

            'TipoRelacion
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_Comprobante_CfdiRelacionados_TipoRelacion(cValidacion, xmlDoc, ns_cfd)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'UUID
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_Comprobante_CfdiRelacionados_UUID(cValidacion, xmlDoc, ns_cfd)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        End If

        'NODO EMISOR

        '   Validacion de R.F.C. del Emisor
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaRFCEmisor(cValidacion, xmlDoc, ns_cfd, _version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaNombreEmisor(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaRegimenFiscal(cValidacion, xmlDoc, ns_cfd, _version, _tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'NODO RECEPTOR

        '   Validacion de R.F.C.
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaRFCReceptor(cValidacion, xmlDoc, ns_cfd, _version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida Nombre
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaNombreReceptor(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida Residencia Fiscal
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaResidenciaFiscal(cValidacion, xmlDoc, ns_cfd, _tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida NumRegIdTrib
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaNumRegIdTrib(cValidacion, xmlDoc, ns_cfd, _tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida UsoCFDI
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaUsoCfdi(cValidacion, xmlDoc, ns_cfd, _version, _tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'NODO NOMINA
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_Version(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_TipoNomina(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_FechaPago(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_FechaInicialPago(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_FechaFinalPago(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_NumDiasPagados(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_TotalPercepciones(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_TotalDeducciones(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_Nomina_TotalOtrosPagos(cValidacion, xmlDoc, ns_cfd, varManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)


        '///////////FIN NOMINA///////////
    End Sub

    'listo_falta probar addenda
    Private Sub AplicaReglasValidacionEstructuraYAddenda(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal)
        Dim nodoValidacion As XmlDocumentFragment
        Dim cValidacion As ValidacionClass

        '   Validacion de Estructura, Esquema y Addenda
        'cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaEstructuraAddenda(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado, version)
        'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Prefijo
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaPrefijoCFDI(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    'listo
    Private Sub AplicaReglasValidacionContenido(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal, ByVal _tipoComprobante As String, ByRef vManager As XmlNamespaceManager)
        Dim cValidacion As ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Modificacion de Caracteres por Correos
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_ValidaModificacionDeCaracteres(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Espacios en Blanco
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_ValidaEspaciosEnBlanco(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '////////////////INICIO CONCEPTOS///////////'
        '   Validacion ClaveProdServ
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaClaveProducto(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion NoIdentificacion
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaConceptosNoIdentificacion(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion Cantidad
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaConceptosCantidad(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion ClaveUnidad
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaClaveUnidad(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion Unidad
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaConceptosUnidad(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion Descripcion
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaConceptosDescripcion(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion ValorUnitario
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaConceptosValorUnitario(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida Importe
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaConceptosImporte(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida Descuento
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaConceptosDescuento(cValidacion, xmlDoc, ns_cfd, version, _tipoComprobante, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        '////////////////FINALIZA CONCEPTOS///////////'


        '////////////////INICIO NOMINA12 EMISOR///////////'
        'Valida Curp
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Emisor_Curp(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida RegistroPatronal
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Emisor_RegistroPatronal(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida RfcPatronOrigen
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Emisor_RfcPatronOrigen(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida OrigenRecurso
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Emisor_OrigenRecurso(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida MontoRecursoPropio
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Emisor_MontoRecursoPropio(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        '////////////////FINALIZA NOMINA12 EMISOR///////////'


        '////////////////INICIO NOMINA12 RECEPTOR///////////'
        'Valida Curp
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_Curp(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida NumSeguridadSocial
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_NumSeguridadSocial(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida FechaInicioRelLaboral
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_FechaInicioRelLaboral(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida Antigüedad
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_Antiguedad(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida TipoContrato
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_TipoContrato(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida Sindicalizado
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_Sindicalizado(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        'Valida TipoJornada
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_TipoJornada(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TipoRegimen
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_TipoRegimen(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de NumEmpleado
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_NumEmpleado(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Departamento
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_Departamento(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Puesto
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_Puesto(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de RiesgoPuesto
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_RiesgoPuesto(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de PeriocidadPago
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_RiesgoPuesto(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Banco en Nominas
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_Banco(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de CuentaBancaria
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_CuentaBancaria(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de SalarioDiarioIntegrado
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_SalarioDiarioIntegrado(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de ClaveEntFed
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_Valida_Nomina12_Receptor_ClaveEntFed(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _ns_Nomina12).Item("Receptor", _ns_Nomina12).Item("SubContratacion", _ns_Nomina12) Is Nothing Then
            '   Validacion de RfcLabora
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_Valida_Nomina12_Receptor_RfcLabora(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de PorcentajeTiempo
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_Valida_Nomina12_Receptor_PorcentajeTiempo(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        End If
        '////////////////FIN NOMINA12 RECEPTOR///////////'

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    'construccion
    Private Sub AplicaReglasValidacionFormulas(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Subtotal
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaSubtotal(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Descuento
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaDescuento(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Moneda
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaMoneda(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TipoCambio
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTipoCambio(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Total
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTotal(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '////////////////INICIO NOMINA12 PERCEPCIONES///////////'
        '   Validacion de TotalSueldos en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalSueldo(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TotalSeparacionIndemnizacion en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalSeparacionIndemnizacion(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TotalJubilacionPensionRetiro en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalJubilacionPensionRetiro(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TotalGravado en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalGravado(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TotalExento en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalExento(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TotalExento en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalExento(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '/////Percepcion
        '   Validacion de TipoPercepcion en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TipoPercepcion(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Clave en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_Clave(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Concepto en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_Concepto(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de ImporteGravado en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_ImporteGravado(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de ImporteExento en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_ImporteExento(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '/////nodo AccionesOTitulos
        '   Validacion de ImporteGravado en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_ValorMercado(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de ImporteExento en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_PrecioAlOtorgarse(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '/////nodo HorasExtra
        '   Validacion de Dias en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_Dias(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TipoHoras en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TipoHoras(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de HoraExtra en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_HorasExtra(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de ImportePagado en Percepciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_ImportePagado(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '////nodo JubilacionPensionRetiro
        If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _ns_Nomina12).Item("Percepciones", _ns_Nomina12).Item("JubilacionPensionRetiro", _ns_Nomina12) Is Nothing Then

            '   Validacion de TotalUnaExhibicion en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalUnaExhibicion(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de TotalParcialidad en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalParcialidad(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de MontoDiario en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_MontoDiario(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de IngresoAcumulable en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_IngresoAcumulable(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de IngresoNoAcumulable en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_IngresoNoAcumulable(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        End If

        '////nodo SeparacionIndemnizacion
        If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _ns_Nomina12).Item("Percepciones", _ns_Nomina12).Item("SeparacionIndemnizacion", _ns_Nomina12) Is Nothing Then
            '   Validacion de TotalPagado en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_TotalPagado(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de NumAñosServicio en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_NumAniosServicio(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de UltimoSueldoMensOrd en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_UltimoSueldoMensOrd(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de IngresoAcumulable en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_SeparacionIndemnizacion_IngresoAcumulable(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de IngresoNoAcumulable en Percepciones
            cValidacion = New ValidacionClass
            gValidacionFormulas.GPO4_Valida_Nomina12_Percepciones_SeparacionIndemnizacion_IngresoNoAcumulable(cValidacion, xmlDoc, ns_cfd, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        End If
        '////////////////FIN NOMINA12 PERCEPCIONES///////////'

        '////////////////INICIO NOMINA12 DEDUCCIONES///////////'
        '   Validacion de TotalOtrasDeducciones en Deducciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Deducciones_TotalOtrasDeducciones(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de TotalImpuestosRetenidos en Deducciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Deducciones_TotalImpuestosRetenidos(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '///nodo deduccion
        '   Validacion de TipoDeduccion en Deducciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Deducciones_TipoDeduccion(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Clave en Deducciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Deducciones_Clave(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Concepto en Deducciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Deducciones_Concepto(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Importe en Deducciones
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Deducciones_Importe(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        '////////////////FIN NOMINA12 DEDUCCIONES///////////'


        '////////////////INICIO NOMINA12 OTROPAGOS///////////'

        '////////////////FIN NOMINA12 OTROSPAGOS///////////'


        '////////////////INICIO NOMINA12 INCAPACIDADES///////////'
        '   Validacion de DiasIncapcidad en Incapacidades
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_Valida_Nomina12_Incapacidades_DiasIncapacidad(cValidacion, xmlDoc, ns_cfd, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        '////////////////FIN NOMINA12 INCAPACIDADES///////////'

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    'listo
    Private Sub AplicaReglasValidacionOtros(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim cValidacion As ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Timbre
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaEncriptacionSelloTimbrado(cValidacion, xmlDoc, ns_cfd, pathCertifidado, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion del nodo Impuestos del nodo Padre Concepto
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaNodo_Conceptos_Impuestos(cValidacion, xmlDoc, ns_cfd, version, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion del nodo InformacionAduanera del nodo Padre Concepto
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaNodo_Conceptos_InformacionAduanera(cValidacion, xmlDoc, ns_cfd, version, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion del nodo CuentaPredial del nodo Padre Concepto
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaNodo_Conceptos_CuentaPredial(cValidacion, xmlDoc, ns_cfd, version, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion del nodo ComplementoConcepto del nodo Padre Concepto
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaNodo_Conceptos_ComplementoConcepto(cValidacion, xmlDoc, ns_cfd, version, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion del nodo Parte del nodo Padre Concepto
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaNodo_Conceptos_Parte(cValidacion, xmlDoc, ns_cfd, version, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion del nodo Parte Impuestos
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaNodo_Impuestos(cValidacion, xmlDoc, ns_cfd, version, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    'listo
    Private Sub AplicaReglasValidacionEstatus(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal)
        Dim cValidacion As ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Estatus
        cValidacion = New ValidacionClass
        gValidacionEstatus.GPO6_ValidaEstatus(cValidacion, xmlDoc, ns_cfd, Version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub
End Class
