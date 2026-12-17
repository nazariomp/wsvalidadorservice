Imports System.Xml

Public Class ResultadoClass

    Private _error As String = "False"
    Private _motivoError As String = ""
    Private _estado As String = "Sin Validar"
    Private _estadoId As String = "0"
    Private _noValidaciones As String = "0"
    Private _noValidos As String = "0"
    Private _noInvalidos As String = "0"
    Private _noAlertas As String = "0"
    Private _noRegistroSAT As String = "0"
    Private _fechaValidacion As String = ""
    Private _niv As String = ""

    Public Property ErrorDesc() As String
        Get
            Return _error
        End Get
        Set(ByVal value As String)
            _error = value
        End Set
    End Property

    Public Property MotivoError() As String
        Get
            Return _motivoError
        End Get
        Set(ByVal value As String)
            _motivoError = value
        End Set
    End Property

    Public Property Estado() As String
        Get
            Return _estado
        End Get
        Set(ByVal value As String)
            _estado = value
        End Set
    End Property

    Public Property EstadoId() As String
        Get
            Return _estadoId
        End Get
        Set(ByVal value As String)
            _estadoId = value
        End Set
    End Property

    Public Property NoValidaciones() As String
        Get
            Return _noValidaciones
        End Get
        Set(ByVal value As String)
            _noValidaciones = value
        End Set
    End Property

    Public Property NoValidos() As String
        Get
            Return _noValidos
        End Get
        Set(ByVal value As String)
            _noValidos = value
        End Set
    End Property

    Public Property NoInvalidos() As String
        Get
            Return _noInvalidos
        End Get
        Set(ByVal value As String)
            _noInvalidos = value
        End Set
    End Property

    Public Property NoAlertas() As String
        Get
            Return _noAlertas
        End Get
        Set(ByVal value As String)
            _noAlertas = value
        End Set
    End Property

    Public Property NoRegistroSAT() As String
        Get
            Return _noRegistroSAT
        End Get
        Set(ByVal value As String)
            _noRegistroSAT = value
        End Set
    End Property

    Public Property FechaValidacion() As String
        Get
            Return _fechaValidacion
        End Get
        Set(ByVal value As String)
            _fechaValidacion = value
        End Set
    End Property

    Public Property NIV() As String
        Get
            Return _niv
        End Get
        Set(ByVal value As String)
            _niv = value
        End Set
    End Property

    Public Function ToXML() As XmlDocument
        Dim _strXML As XmlDocument = New XmlDocument
        Dim _elemento As XmlElement
        Dim _atributo As XmlAttribute

        Try
            _elemento = _strXML.CreateNode(XmlNodeType.Element, "Resultado", Nothing)

            _atributo = _strXML.CreateAttribute("Error")
            _atributo.Value = _error
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("MotivoError")
            _atributo.Value = _motivoError
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("Estado")
            _atributo.Value = _estado
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("EstadoId")
            _atributo.Value = _estadoId
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("NoValidaciones")
            _atributo.Value = _noValidaciones
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("NoValidos")
            _atributo.Value = _noValidos
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("NoInvalidos")
            _atributo.Value = _noInvalidos
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("NoAlertas")
            _atributo.Value = _noAlertas
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("NoRegistroSAT")
            _atributo.Value = _noRegistroSAT
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("FechaValidacion")
            _atributo.Value = _fechaValidacion
            _elemento.Attributes.Append(_atributo)

            _atributo = _strXML.CreateAttribute("NIV")
            _atributo.Value = _niv
            _elemento.Attributes.Append(_atributo)

            _strXML.AppendChild(_elemento)

            Return _strXML
        Catch ex As Exception
            Return Nothing
        End Try
    End Function

End Class
