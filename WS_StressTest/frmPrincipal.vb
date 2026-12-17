Imports System.Threading

Public Class frmPrincipal

    Private Delegate Sub Del_ThreadEnd(ByVal milisegundos As Int64)
    Private NoIntentos As Int64 = 0
    Private SumaTiempo As Int64 = 0

    Private Sub frmPrincipal_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        GridDefaults()
    End Sub

    Private Sub GridDefaults()
        dgvResultados.AutoGenerateColumns = False
        dgvResultados.AllowUserToAddRows = False
        dgvResultados.AllowUserToDeleteRows = False


        Dim colNoTh As New DataGridViewTextBoxColumn
        With colNoTh
            .Name = "No. Intento"
            .DataPropertyName = "NoThread"
            .Width = 100
        End With
        dgvResultados.Columns.Add(colNoTh)

        Dim colDuracion As New DataGridViewTextBoxColumn
        With colDuracion
            .Name = "Duración (milisegs)"
            .DataPropertyName = "Duracion"
            .Width = 200
        End With
        dgvResultados.Columns.Add(colDuracion)

        dgvResultados.DataSource = DefaulDataTable()

    End Sub

    Private Sub ThreadCallWebService()
        Dim servicio As New ServiceReference1.servicioValidacionSoapClient
        Dim respuesta As String = ""
        Dim start As Date = Date.Now
        Dim xmlDoc As Xml.XmlDocument

        Try
            xmlDoc = New Xml.XmlDocument
            xmlDoc.Load("XML/xml.xml")
            respuesta = servicio.ValidarFactura(xmlDoc.InnerXml, 2, "8618D3DB-5565-4FF0-BA1E-44AD25F9F5AD")
        Catch ex As Exception

        End Try

        Dim _end As Date = Date.Now
        Dim duration As TimeSpan = _end.Subtract(start)
        Me.BeginInvoke(New Del_ThreadEnd(AddressOf Me.AgregaResultado), duration.Milliseconds)
    End Sub

    Private Sub AgregaResultado(ByVal milisegundos As Int64)
        Dim _dtResultados As DataTable
        Dim _row As DataRow
        NoIntentos += 1
        _dtResultados = dgvResultados.DataSource
        _row = _dtResultados.NewRow
        _row.Item("NoThread") = NoIntentos
        _row.Item("Duracion") = milisegundos
        _dtResultados.Rows.Add(_row)

        SumaTiempo += milisegundos
        lblTiempo.Text = SumaTiempo / NoIntentos
    End Sub

    Private Function DefaulDataTable() As DataTable
        Dim _dtResultados As New DataTable
        Dim _col As DataColumn

        _col = New DataColumn
        _col.ColumnName = "NoThread"
        _col.DataType = System.Type.GetType("System.String")
        _dtResultados.Columns.Add(_col)

        _col = New DataColumn
        _col.ColumnName = "Duracion"
        _col.DataType = System.Type.GetType("System.String")
        _dtResultados.Columns.Add(_col)

        Return _dtResultados
    End Function

    Private Sub btnIniciar_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnIniciar.Click
        Dim _th As System.Threading.Thread
        NoIntentos = 0
        SumaTiempo = 0

        For noIntento As Int16 = 1 To numIntentos.Value
            _th = New Threading.Thread(AddressOf ThreadCallWebService)
            _th.Start()
        Next

    End Sub

End Class



