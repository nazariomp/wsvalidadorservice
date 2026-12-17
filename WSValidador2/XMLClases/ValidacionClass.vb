Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales

Public Class ValidacionClass

    Private _nombre As String = ""
    Private _descripcion As String = ""
    Private _error As String = ""
    Private _estado As String = ""
    Private _estadoId As String = ""
    Private _reglaId As String = ""
    Private _baseFundamento As String = ""
    Private _fundamento As String = ""
    Private _infoResultado As String = ""
    Private _infoTecnica As String = ""

    Public Sub New()

    End Sub

    Public Sub New(ByVal reglaId As String, ByVal nombre As String)
        _nombre = nombre
        _reglaId = reglaId
    End Sub

    Public Property ErrorDesc() As String
        Get
            Return _error
        End Get
        Set(ByVal value As String)
            _error = value
        End Set
    End Property

    Public Property Nombre() As String
        Get
            Return _nombre
        End Get
        Set(ByVal value As String)
            _nombre = value
        End Set
    End Property

    Public Property Descripcion() As String
        Get
            Return _descripcion
        End Get
        Set(ByVal value As String)
            _descripcion = value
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

    Public Property ReglaId() As String
        Get
            Return _reglaId
        End Get
        Set(ByVal value As String)
            _reglaId = value
        End Set
    End Property

    Public Property BaseFundamento() As String
        Get
            Return _baseFundamento
        End Get
        Set(ByVal value As String)
            _baseFundamento = value
        End Set
    End Property

    Public Property Fundamento() As String
        Get
            Return _fundamento
        End Get
        Set(ByVal value As String)
            _fundamento = value
        End Set
    End Property

    Public Property InfoTecnica() As String
        Get
            Return _infoTecnica
        End Get
        Set(ByVal value As String)
            _infoTecnica = value
        End Set
    End Property

    Public Property InfoResultado() As String
        Get
            Return _infoResultado
        End Get
        Set(ByVal value As String)
            _infoResultado = value
        End Set
    End Property

    Public Function ToXML() As String
        Dim _strXML As String = ""

        Try
            _strXML = "<Validacion "
            _strXML &= "Nombre=""" & ReplaceChars(_nombre) & """ "
            _strXML &= "Descripcion=""" & ReplaceChars(_descripcion) & """ "
            _strXML &= "Error=""" & ReplaceChars(_error) & """ "
            _strXML &= "InfoResultado=""" & ReplaceChars(_infoResultado) & """ "
            _strXML &= "Estado=""" & ReplaceChars(_estado) & """ "
            _strXML &= "EstadoId=""" & ReplaceChars(_estadoId) & """ "
            _strXML &= "ReglaId=""" & ReplaceChars(_reglaId) & """ "
            _strXML &= "BaseFundamento=""" & ReplaceChars(_baseFundamento) & """ "
            _strXML &= "Fundamento=""" & ReplaceChars(_fundamento) & """ "
            _strXML &= "InfoTecnica=""" & ReplaceChars(_infoTecnica) & """ />"
            Return _strXML
        Catch ex As Exception
            Return ""
        End Try
    End Function

End Class
