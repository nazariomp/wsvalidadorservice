Imports System.Xml
Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales

Public Class ValidaCFDI32

    Private ns_cfd As String = nmsp3
    Private pathCertifidado As String = ""
    Private xmlDoc As XmlDocument
    Private xmlResultado As XmlDocument = New XmlDocument
    Private gValidacionSAT As New GrupoSAT
    Private gValidacionEstructura As New GrupoEstructura
    Private gValidacionContenido As New GrupoContenido
    Private gValidacionFormulas As New GrupoFormulas
    Private gValidacionOtros As New GrupoOtros
    Private _nmsp_Nomina As String = "http://www.sat.gob.mx/nomina"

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
            'modificado el 15-03-2015
            ' nodo.InnerXml = cEncabezado.ToXML
            nodo.InnerXml = Replace(cEncabezado.ToXML, "&", "&amp;")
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
        Dim blnNomina As Boolean = False

        '   Validacion de Modificacion de Caracteres por Correos
        cValidacion = New ValidacionClass
        gValidacionContenido.GPO3_ValidaModificacionDeCaracteres(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        ''Se busca si existe el Nodo de Nomina
        Try
            If Not xmlDoc("Comprobante", ns_cfd).Item("Complemento", ns_cfd).Item("Nomina", _nmsp_Nomina) Is Nothing Then
                blnNomina = True
            Else
                blnNomina = False
            End If
        Catch ex As Exception
            blnNomina = False
        End Try

        If blnNomina = True Then

            '   Validacion de Tipo Regimen Empleado en Nominas
            cValidacion = New ValidacionClass
            gValidacionContenido.GPO3_ValidaTipoRegimenEmpleado(cValidacion, xmlDoc, ns_cfd)
            AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
            ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

            '   Validacion de Banco en Nominas
            gValidacionContenido.GPO3_ValidaBanco(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Riesgo Puesto en Nominas
            gValidacionContenido.GPO3_ValidaRiesgoPuesto(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Tipo de Percepciones
            gValidacionContenido.GPO3_ValidaTipoPercepcion(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Tipo de Deduccion
            gValidacionContenido.GPO3_ValidaTipoDeduccion(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

            '   Validacion de Tipo de Incapacidad
            gValidacionContenido.GPO3_ValidaTipoIncapacidad(xmlDoc, ns_cfd, _nodo, _mostrarSoloInvalidos, xmlResultado)

        End If

        '   Validacion de Espacios en Blanco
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

        '   Validacion de Total de Impuestos Trasladados
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTotalImpuestosTrasladados(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Total de Impuestos Retenidos
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTotalImpuestosRetenidos(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Total de Impuestos LOCALES Trasladados
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTotalImpuestosLocalesTrasladados(cValidacion, xmlDoc, ns_cfd)
        AgregaValidacionAPadre(_mostrarSoloInvalidos, cValidacion, xmlResultado, nodoValidacion, _nodo)
        ContabilizaValidacionGrupo(_nodo.ChildNodes(0), cValidacion.EstadoId)

        '   Validacion de Total de Impuestos LOCALES Retenidos
        cValidacion = New ValidacionClass
        gValidacionFormulas.GPO4_ValidaTotalImpuestosLocalesRetenidos(cValidacion, xmlDoc, ns_cfd)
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
