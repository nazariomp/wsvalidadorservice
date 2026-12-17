Imports WSValidador2.CLASES.FUNCIONES.FuncionesGenerales

Public Class EncabezadoClass

    Private _emisor As String = ""
    Private _razonEmisor As String = ""
    Private _receptor As String = ""
    Private _razonReceptor As String = ""
    Private _fechaComprobante As String = ""
    Private _version As String = ""
    Private _serie As String = ""
    Private _folio As String = ""
    Private _UUID As String = ""
    Private _importe As String = ""

    Public Property Emisor() As String
        Get
            Return _emisor
        End Get
        Set(ByVal value As String)
            _emisor = value
        End Set
    End Property

    Public Property RazonEmisor() As String
        Get
            Return _razonEmisor
        End Get
        Set(ByVal value As String)
            _razonEmisor = value
        End Set
    End Property

    Public Property Receptor() As String
        Get
            Return _receptor
        End Get
        Set(ByVal value As String)
            _receptor = value
        End Set
    End Property

    Public Property RazonReceptor() As String
        Get
            Return _razonReceptor
        End Get
        Set(ByVal value As String)
            _razonReceptor = value
        End Set
    End Property

    Public Property FechaComprobante() As String
        Get
            Return _fechaComprobante
        End Get
        Set(ByVal value As String)
            _fechaComprobante = value
        End Set
    End Property

    Public Property Version() As String
        Get
            Return _version
        End Get
        Set(ByVal value As String)
            _version = value
        End Set
    End Property

    Public Property Serie() As String
        Get
            Return _serie
        End Get
        Set(ByVal value As String)
            _serie = value
        End Set
    End Property

    Public Property Folio() As String
        Get
            Return _folio
        End Get
        Set(ByVal value As String)
            _folio = value
        End Set
    End Property

    Public Property UUID() As String
        Get
            Return _UUID
        End Get
        Set(ByVal value As String)
            _UUID = value
        End Set
    End Property

    Public Property Importe() As String
        Get
            Return _importe
        End Get
        Set(ByVal value As String)
            _importe = value
        End Set
    End Property

    Public Function ToXML() As String
        Dim _strXML As String = ""

        Try
            _strXML = "<Encabezado "
            _strXML &= "Emisor=""" & ReplaceChars(_emisor) & """ "
            _strXML &= "RazonEmisor=""" & ReplaceChars(_razonEmisor) & """ "
            _strXML &= "Receptor=""" & ReplaceChars(_receptor) & """ "
            _strXML &= "RazonReceptor=""" & ReplaceChars(_razonReceptor) & """ "
            _strXML &= "FechaComprobante=""" & ReplaceChars(_fechaComprobante) & """ "
            _strXML &= "Version=""" & ReplaceChars(_version) & """ "
            _strXML &= "Serie=""" & ReplaceChars(_serie) & """ "
            _strXML &= "Folio=""" & ReplaceChars(_folio) & """ "
            _strXML &= "UUID=""" & ReplaceChars(_UUID) & """ "
            _strXML &= "Importe=""" & ReplaceChars(_importe) & """ />"
            Return _strXML
        Catch ex As Exception
            Return ""
        End Try
    End Function

End Class

