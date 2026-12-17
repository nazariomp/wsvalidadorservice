Imports WSUpgrade.CLASES.FUNCIONES.FuncionesGenerales

Public Class GrupoClass

    Private _nombre As String = ""
    Private _descripcion As String = ""
    Private _error As String = ""
    Private _estado As String = ""
    Private _estadoId As String = ""
    Private _noValidaciones As String = ""
    Private _noValidos As String = ""
    Private _noInvalidos As String = ""
    Private _noAlertas As String = ""
    Private _noRegistroSAT As String = ""
    Private _grupoId As String = ""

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

    Public Property _ErrorDesc() As String
        Get
            Return _error
        End Get
        Set(ByVal value As String)
            _error = value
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

    Public Property GrupoId() As String
        Get
            Return _grupoId
        End Get
        Set(ByVal value As String)
            _grupoId = value
        End Set
    End Property

    Public Function ToXML() As String
        Dim _strXML As String = ""

        Try
            _strXML = "<Grupo "
            _strXML &= "Nombre=""" & replaceChars(_nombre) & """ "
            _strXML &= "Descripcion=""" & ReplaceChars(_descripcion) & """ "
            _strXML &= "Error=""" & ReplaceChars(_error) & """ "
            _strXML &= "Estado=""" & ReplaceChars(_estado) & """ "
            _strXML &= "EstadoId=""" & ReplaceChars(_estadoId) & """ "
            _strXML &= "NoValidaciones=""" & ReplaceChars(_noValidaciones) & """ "
            _strXML &= "NoValidos=""" & ReplaceChars(_noValidos) & """ "
            _strXML &= "NoInvalidos=""" & ReplaceChars(_noInvalidos) & """ "
            _strXML &= "NoAlertas=""" & ReplaceChars(_noAlertas) & """ "
            _strXML &= "NoRegistroSAT=""" & ReplaceChars(_noRegistroSAT) & """ "
            _strXML &= "GrupoId=""" & ReplaceChars(_grupoId) & """ />"
            Return _strXML
        Catch ex As Exception
            Return ""
        End Try
    End Function

End Class
