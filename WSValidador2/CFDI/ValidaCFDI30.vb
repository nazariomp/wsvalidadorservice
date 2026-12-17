Imports System.Xml
Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales

Public Class ValidaCFDI30

    Private ns_cfd As String = nmsp3
    Private pathCertifidado As String = ""
    Private xmlDoc As XmlDocument
    Private xmlResultado As XmlDocument = New XmlDocument
    Private gValidacionSAT As New GrupoSAT
    Private gValidacionEstructura As New GrupoEstructura
    Private gValidacionContenido As New GrupoContenido
    Private gValidacionFormulas As New GrupoFormulas
    Private gValidacionOtros As New GrupoOtros

    Public Function ValidaComprobante(ByVal _xmlDoc As XmlDocument, ByVal mapPath As String, ByVal _mostrarSoloInvalidos As Boolean) As String
        Dim resultado As String = ""
        Dim cResultado As New ResultadoClass
        Dim cEncabezado As New EncabezadoClass
        Dim cGrupoSAT As New GrupoClass
        Dim cGrupoEstructura As New GrupoClass
        Dim cGrupoContenido As New GrupoClass
        Dim cGrupoFormulas As New GrupoClass
        Dim cGrupoOtros As New GrupoClass
        Dim nodo As XmlDocumentFragment
        Dim _guid As Guid

        Try

            pathCertifidado = mapPath
            xmlDoc = _xmlDoc

            '   Inicializa el Elemento de Resultado
            _guid = Guid.NewGuid
            cResultado.NIV = _guid.ToString
            cResultado.FechaValidacion = Now.ToString
            xmlResultado = cResultado.ToXML

            '   Agrega el Encabezado
            GeneraEncabezado(cEncabezado, xmlDoc, ns_cfd)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cEncabezado.ToXML
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO SAT
            gValidacionSAT.GeneraGrupoSAT(cGrupoSAT)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoSAT.ToXML
            AplicaReglasValidacionSAT(nodo, _mostrarSoloInvalidos)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO ESTRUCTURA, ESQUEMA Y ADDENDA
            gValidacionEstructura.GeneraGrupoEstructura(cGrupoEstructura)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoEstructura.ToXML
            AplicaReglasValidacionEstructuraYAddenda(nodo, _mostrarSoloInvalidos)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO CONTENIDO
            gValidacionContenido.GeneraGrupoContenido(cGrupoContenido)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoContenido.ToXML
            AplicaReglasValidacionContenido(nodo, _mostrarSoloInvalidos)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            '   CREA GRUPO FORMULAS
            gValidacionFormulas.GeneraGrupoFormulas(cGrupoFormulas)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoFormulas.ToXML
            AplicaReglasValidacionFormulas(nodo, _mostrarSoloInvalidos)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)

            gValidacionOtros.GeneraGrupoOtros(cGrupoOtros)
            nodo = xmlResultado.CreateDocumentFragment
            nodo.InnerXml = cGrupoOtros.ToXML
            AplicaReglasValidacionOtros(nodo, _mostrarSoloInvalidos)
            xmlResultado.SelectSingleNode("Resultado").AppendChild(nodo)



            '   RECALCULA TOTALES
            CalculaResultadoValidacion(xmlResultado.SelectSingleNode("Resultado"))
            resultado = xmlResultado.OuterXml
        Catch ex As Exception
            resultado = ex.Message
        End Try
        Return resultado
    End Function

    Private Sub AplicaReglasValidacionSAT(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment
        Dim _flgExisteCertificado As Boolean = False

        '_mostrarSoloInvalidos = False

        '   Validacion de R.F.C. del Emisor
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaRFCEmisor(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de R.F.C. del Receptor
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaRFCReceptor(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Version por Fecha de Comprobante
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaVersionPorFecha(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de No. de Certificado
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaNumeroDeCertificado(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Encriptación del Sello Digital
        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaEncriptacionSello(cValidacion, xmlDoc, ns_cfd, pathCertifidado)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        cValidacion = New ValidacionClass
        gValidacionSAT.GPO1_ValidaContenidoCertificado(cValidacion, xmlDoc, ns_cfd, pathCertifidado, _flgExisteCertificado)
        If _flgExisteCertificado Then
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)
        End If

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    Private Sub AplicaReglasValidacionEstructuraYAddenda(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean)
        Dim nodoValidacion As XmlDocumentFragment
        Dim cValidacion As New ValidacionClass

        '   Validacion de Estructura, Esquema y Addenda
        gValidacionEstructura.GPO2_ValidaEstructuraAddenda(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

        '   Validacion de Prefijo
        cValidacion = New ValidacionClass
        gValidacionEstructura.GPO2_ValidaPrefijoCFDI(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    Private Sub AplicaReglasValidacionContenido(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Modificacion de Caracteres por Correos
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_ValidaModificacionDeCaracteres(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Espacios en Blanco
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_ValidaEspaciosEnBlanco(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))
    End Sub

    Private Sub AplicaReglasValidacionFormulas(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Subtotal
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaSubtotal(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Total
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTotal(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Total
        gValidacionFormulas.GPO4_ValidaImporteEnConcepto(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub

    Private Sub AplicaReglasValidacionOtros(ByRef _nodo As XmlNode, ByVal _mostrarSoloInvalidos As Boolean)
        Dim cValidacion As New ValidacionClass
        Dim nodoValidacion As XmlDocumentFragment

        '   Validacion de Timbre
        cValidacion = New ValidacionClass
        gValidacionOtros.GPO5_ValidaEncriptacionSelloTimbrado(cValidacion, xmlDoc, ns_cfd, pathCertifidado)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        AsignaEstadoDeGrupo(_nodo.ChildNodes(0))

    End Sub



End Class
