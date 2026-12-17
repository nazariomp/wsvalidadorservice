Imports System.Xml
Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales


Public Class ValidaCFDIPagos40

    Private ns_cfd As String = nmsp4
    Private pathCertifidado As String = ""
    Private xmlDoc As XmlDocument
    Private xmlResultado As XmlDocument = New XmlDocument
    Private gValidacionSAT As New GrupoSAT
    Private gValidacionEstructura As New GrupoEstructura
    Private gValidacionContenido As New GrupoContenido
    Private gValidacionFormulas As New GrupoFormulas
    Private gValidacionOtros As New GrupoOtros
    Private gValidacionEstatus As New GrupoEstatus
    Private _nmsp_Pagos As String = pago20
    Private version As Decimal = 0.0
    Private tipoComprobante As String = ""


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
        varManager.AddNamespace("cfdi", "http://www.sat.gob.mx/cfd/4")
        varManager.AddNamespace("tfd", "http://www.sat.gob.mx/TimbreFiscalDigital")
        varManager.AddNamespace("implocal", "http://www.sat.gob.mx/implocal")
        varManager.AddNamespace("pago20", "http://www.sat.gob.mx/Pagos20")

        Try

            pathCertifidado = mapPath
            xmlDoc = _xmlDoc

            '   Version 
            'version = GetVersion(xmlDoc)

            'TipoComprobante()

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
            AplicaReglasValidacionEstructuraYAddenda(nodo, _mostrarSoloInvalidos, version, varManager)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO CONTENIDO
            gValidacionContenido.GeneraGrupoContenido(cGrupoContenido)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoContenido.ToXML
            AplicaReglasValidacionContenido(nodo, _mostrarSoloInvalidos, version)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO FORMULAS
            gValidacionFormulas.GeneraGrupoFormulas(cGrupoFormulas)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoFormulas.ToXML
            AplicaReglasValidacionFormulas(nodo, _mostrarSoloInvalidos, version, tipoComprobante)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   OTROS
            gValidacionOtros.GeneraGrupoOtros(cGrupoOtros)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoOtros.ToXML
            AplicaReglasValidacionOtros(nodo, _mostrarSoloInvalidos, version, tipoComprobante, varManager)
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

    Private Sub AplicaReglasValidacionSAT(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment
        Dim _flgExisteCertificado As Boolean = False,
            _flgRelacion As Boolean = False

        '_mostrarSoloInvalidos = False

        '   Validacion de R.F.C. del Emisor
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaRFCEmisor(cValidacion, xmlDoc, ns_cfd, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de R.F.C. del Receptor
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaRFCReceptor(cValidacion, xmlDoc, ns_cfd, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Version por Fecha de Comprobante
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaVersionPorFecha(cValidacion, xmlDoc, ns_cfd, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de No. de Certificado
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaNumeroDeCertificado(cValidacion, xmlDoc, ns_cfd, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Encriptación del Sello Digital
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaEncriptacionSello(cValidacion, xmlDoc, ns_cfd, pathCertifidado, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        'gValidacionSAT.GPO1_ValidaContenidoCertificado(cValidacion, xmlDoc, ns_cfd, pathCertifidado, _flgExisteCertificado, version)
        If _flgExisteCertificado Then
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        End If


        ''----------------- INICIA CFDI 3.3 ----------------------------------------------------------------------
        'version = GetVersion(xmlDoc)

        If version = 3.3 Or version = 4.0 Then
            'Validacion de Metódo de Pago
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_ValidaMetodoPago(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion de Forma de Pago
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_ValidaFormaPago(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion de Moneda
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_ValidaMoneda(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion de Lugar Expedicion
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_ValidaLugarExpedicion(cValidacion, xmlDoc, ns_cfd, version)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion de CFDI Relacionados
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_ValidaCfdiRelacionado(cValidacion, xmlDoc, ns_cfd, _flgRelacion, version)
            If _flgRelacion Then
                AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
                ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
            End If

            'Validacion de Regimen Fiscal
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_ValidaRegimenFiscal(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
            If _flgRelacion Then
                AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
                ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
            End If

            'Validacion USOCFDI
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaUsoCfdi(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
            If _flgRelacion Then
                AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
                ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
            End If

            ''Validacion de CFDI Relacionados          
            'gValidacionSAT.GPO1_ValidaCfdiRelacionado(cValidacion, xmlDoc, ns_cfd, _flgRelacion, version)
            'If _flgRelacion Then
            '    AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            '    ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
            'End If

            ''----------------- INICIO CFDI Pagos 3.3 ----------------------------------------------------------------------
            ''----------------- INICIO CFDI Pagos 3.3 Nodo Pagos------------------------------------------------------------
            'Validacion nodo Pagos
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_NodoPagos(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion de version
            cValidacion = New ValidacionClass
            gValidacionSAT.GPO1_ValidaVersionComplemento(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida FechaPago
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaFechaPago(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion FormaDePagoP
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaFormaDePagoP(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida MonedaP
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaMonedaP(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida TipoCambioP
            'cValidacion = New ValidacionClass
            'gValidacionContenido.GPO3_ValidaTipoCambioP(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida Monto
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaPagosMonto(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida NumOperacion
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaPagosNumOperacion(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida RfcEmisorCtaOrd
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaPagosRfcEmisorCtaOrd(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida NomBancoOrdExt
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaPagosNomBancoOrdExt(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida CtaOrdenante
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaPagosCtaOrdenante(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida RfcEmisorCtaBen
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaPagosRfcEmisorCtaBen(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida CtaBeneficiario
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaPagosCtaBeneficiario(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida TipoCadPago. Si existe se realizan las validaciones de CertPago, CadPago y SelloPago
            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Pagos", _nmsp_Pagos).Item("Pago", _nmsp_Pagos).Attributes("TipoCadPago") Is Nothing Then

                'Valida TipoCadPago
                'cValidacion = New ValidacionClass
                'gValidacionContenido.GPO3_ValidaTipoCadPago(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
                'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
                'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

                'Valida CertPago
                'cValidacion = New ValidacionClass
                'gValidacionContenido.GPO3_ValidaCertPago(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
                'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
                'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

                'Valida CadPago
                'cValidacion = New ValidacionClass
                'gValidacionContenido.GPO3_ValidaCadPago(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
                'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
                'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

                'Valida SelloPago
                'cValidacion = New ValidacionClass
                'gValidacionContenido.GPO3_ValidaSelloPago(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, tipoComprobante, vManager)
                'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
                'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            End If

            ''----------------- FIN CFDI Pagos 3.3 Nodo Pagos---------------------------------------------------------------

            ''----------------- INICIO CFDI Pagos 3.3 Nodo Pagos DoctoRelacionados------------------------------------------

            'Valida IdDocumento

            gValidacionContenido.GPO3_ValidaPagosIdDocumento(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida Serie
            gValidacionContenido.GPO3_ValidaPagosSerie(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida Folio
            gValidacionContenido.GPO3_ValidaPagosFolio(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida MonedaDR
            gValidacionContenido.GPO3_ValidaPagosMonedaDR(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida TipoCambioDR
            gValidacionContenido.GPO3_ValidaPagosTipoCambioDR(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida NumParcialidad
            gValidacionContenido.GPO3_ValidaPagosNumParcialidad(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida ImpSaldoAnt
            gValidacionContenido.GPO3_ValidaPagosImpSaldoAnt(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida ImpPagado
            gValidacionContenido.GPO3_ValidaPagosImpPagado(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida ImpSaldoInsoluto
            gValidacionContenido.GPO3_ValidaPagosImpSaldoInsoluto(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida Pagos
            gValidacionContenido.GPO3_ValidaPagosImpuestos(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida Nodo Impuestos en ObjetoImp
            gValidacionContenido.GPO3_ValidaPagosObjetoImp(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)


            'Valida Nodo Totales Montos
            gValidacionContenido.GPO3_ValidaPagosTotales(cValidacion, xmlDoc, ns_cfd, _nmsp_Pagos, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            ''----------------- FIN CFDI Pagos 3.3 Nodo Pagos DoctoRelacionados---------------------------------------------

            ''----------------- FIN CFDI 3.3 -------------------------------------------------------------------------------

        End If

        '   Validacion Exportacion
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaExportacion(cValidacion, xmlDoc, ns_cfd, tipoComprobante, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    Private Sub AplicaReglasValidacionEstructuraYAddenda(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal, ByRef vManager As XmlNamespaceManager)
        Dim nodoValidacion As XmlDocumentFragment
        Dim cValidacion As New ValidacionClass

        '   Validacion de Estructura, Esquema y Addenda
        'gValidacionEstructura.GPO2_ValidaEstructuraAddenda(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado, version)

        '   Validacion de Prefijo
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaPrefijoCFDI(cValidacion, xmlDoc, ns_cfd)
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

        'Valida que los CFDI Relacionados sean diferentes a los IdDocumentos del nodo DoctoRelacionado
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaRelacionadosyIdDocumentos(cValidacion, xmlDoc, ns_cfd, version, vManager)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    Private Sub AplicaReglasValidacionContenido(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment
        Dim blnPagos As Boolean = False

        '   Validacion de Modificacion de Caracteres por Correos
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_ValidaModificacionDeCaracteres(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        ''Se busca si existe el Nodo de Pagos
        Try
            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("pago20:Pagos", _nmsp_Pagos) Is Nothing Then
                blnPagos = True
            Else
                blnPagos = False
            End If
        Catch ex As Exception
            blnPagos = False
        End Try

        If blnPagos = True Then

            '   Validacion de Tipo Regimen Empleado en Nominas
            'cValidacion = New ValidacionClass
            'gValidacionContenido.GPO3_ValidaTipoRegimenEmpleado(cValidacion, xmlDoc, ns_cfd)
            'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de Banco en Nominas
            gValidacionContenido.GPO3_ValidaBanco(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Riesgo Puesto en Nominas
            'gValidacionContenido.GPO3_ValidaRiesgoPuesto(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Tipo de Percepciones
            gValidacionContenido.GPO3_ValidaTipoPercepcion(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Tipo de Deduccion
            gValidacionContenido.GPO3_ValidaTipoDeduccion(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Tipo de Incapacidad
            'gValidacionContenido.GPO3_ValidaTipoIncapacidad(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

        End If


        '   Validacion de Espacios en Blanco
        gValidacionContenido.GPO3_ValidaEspaciosEnBlanco(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))
    End Sub

    Private Sub AplicaReglasValidacionFormulas(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal, ByVal tipoComprobante As String)
        Dim cValidacion As ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Subtotal
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaSubtotal(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Total
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTotal(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    Private Sub AplicaReglasValidacionOtros(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal, ByVal tipoComprobante As String, ByRef vManager As XmlNamespaceManager)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Timbre
        'cValidacion = New ValidacionClass
        'gValidacionOtros.GPO5_ValidaEncriptacionSelloTimbrado(cValidacion, xmlDoc, ns_cfd, pathCertifidado)
        'AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        'ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)


        ''----------------- INICIA CFDI 3.3 ----------------------------------------------------------------------
        'version = GetVersion(xmlDoc)

        If version = 3.3 Then

            'Validacion de ClaveProducto
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaPagosConceptosClaveProdServ(cValidacion, xmlDoc, ns_cfd, version, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida que no existe NoIdentificacion
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaConceptosNoIdentificacion(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida Cantidad
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaConceptosCantidad(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            ''Validacion de ClaveUnidad
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaClaveUnidad(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            ''Validacion de Unidad
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaConceptosUnidad(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            ''Validacion de Descripcion
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaConceptosDescripcion(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion de Valor Unitario
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaConceptosValorUnitario(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Validacion de Importe
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaConceptosImporte(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            'Valida Descuento
            cValidacion = New ValidacionClass
            gValidacionOtros.GPO5_ValidaConceptosDescuento(cValidacion, xmlDoc, ns_cfd, version, tipoComprobante, vManager)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        End If

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    Private Sub AplicaReglasValidacionEstatus(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean, ByVal version As Decimal)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Estatus
        cValidacion = New ValidacionClass
        gValidacionEstatus.GPO6_ValidaEstatus(cValidacion, xmlDoc, ns_cfd, version)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

End Class
