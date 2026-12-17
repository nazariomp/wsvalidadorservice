Public Class Form1

    Private Sub btnValidar_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnValidar.Click
        Dim Servicio As ENDORSE.servicioValidacionSoapClient
        Dim Servicio2 As ENDORSE2.servicioValidacionSoapClient
        Dim Servicio3 As ENDORSE3.servicioValidacionSoapClient
        Dim ServicioBeta As ENDORSEBETA.servicioValidacionSoapClient
        Dim ServicioBetaProd As ENDORSEBETAPROD.servicioValidacionSoapClient
        Dim ServicioUpgrade As ENDORSEUPGRADE.servicioValidacionSoapClient
        Dim ServicioServidor1 As SERVIDOR1.servicioValidacionSoapClient
        Dim validadorTest As WSValidadorTest.servicioValidacionSoapClient
        Dim validador As WSProduccion.servicioValidacionSoapClient

        Dim Version As Integer = 0
        Try
            If rbtCFD.Checked Then
                Version = 2
            ElseIf rbtCFDI.Checked Then
                Version = 3
            ElseIf rbtCBB.Checked Then
                Version = 4
            End If

            validador = New WSProduccion.servicioValidacionSoapClient
            txtBox2.Text = validador.ValidarFactura(txtBox1.Text, 4.0, "8618D3DB-5565-4FF0-BA1E-44AD25F9F5AD")

            'If rbProd.Checked Then
            '    Servicio = New ENDORSE.servicioValidacionSoapClient
            '    txtBox2.Clear()
            '    'txtBox2.Text = Servicio.ValidarFactura(txtBox1.Text, Version, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            '    txtBox2.Text = Servicio.ValidarFactura(txtBox1.Text, Version, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            'ElseIf rbLocal.Checked Then
            '    Servicio2 = New ENDORSE2.servicioValidacionSoapClient
            '    txtBox2.Clear()
            '    'txtBox2.Text = Servicio2.ValidarFactura(txtBox1.Text, Version, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            '    txtBox2.Text = Servicio2.ValidarFactura(txtBox1.Text, Version, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            'ElseIf rbBeta.Checked Then
            '    ServicioBeta = New ENDORSEBETA.servicioValidacionSoapClient
            '    txtBox2.Text = ServicioBeta.validaComprobante(txtBox1.Text, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7", True)
            'ElseIf rbBetaProd.Checked Then
            '    ServicioBetaProd = New ENDORSEBETAPROD.servicioValidacionSoapClient
            '    txtBox2.Text = ServicioBetaProd.validaComprobante(txtBox1.Text, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7", True)
            'ElseIf rbUpgrade.Checked Then
            '    ServicioUpgrade = New ENDORSEUPGRADE.servicioValidacionSoapClient
            '    txtBox2.Text = ServicioUpgrade.ValidarFactura(txtBox1.Text, Version, "91824E25-64A7-45A2-8B63-8A2CBBA9B51B")
            '    'txtBox2.Text = ServicioUpgrade.PreValidarFactura(txtBox1.Text, Version, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            'ElseIf rbServidor1.Checked Then
            '    ServicioServidor1 = New SERVIDOR1.servicioValidacionSoapClient
            '    txtBox2.Text = ServicioServidor1.ValidarFactura(txtBox1.Text, Version, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            '    txtBox2.Text = ServicioServidor1.PreValidarFactura(txtBox1.Text, Version, "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            'Else
            '    Servicio3 = New ENDORSE3.servicioValidacionSoapClient
            '    txtBox2.Clear()
            '    txtBox2.Text = Servicio3.ValidarFactura(txtBox1.Text, Version, "44EAD741-37FD-43C2-B708-5D0AE7700D0E")
            'End If
        Catch ex As Exception
            txtBox2.Text = ex.ToString
        End Try
    End Sub

    Private Sub btnPruebas_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPruebas.Click
        'Dim Servicio2 As ENDORSE2.servicioValidacionSoapClient
        'Servicio2 = New ENDORSE2.servicioValidacionSoapClient
        'txtBox2.Clear()
        'Dim dt As DataTable
        'dt = Servicio2.GETListadoRFCs("8618D3DB-5565-4FF0-BA1E-44AD25F9F5AD")

        If -1 < -0.9 Then
            MsgBox("si")
        Else
            MsgBox("no")
        End If
    End Sub

    Private Sub btnPreValida_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPreValida.Click
        'Dim wsPreVal As New ENDORSE2.servicioValidacionSoapClient
        Dim wsPreValProd As New ENDORSE.servicioValidacionSoapClient
        Try
            'txtBox2.Text = wsPreVal.PreValidarFactura(txtBox1.Text, "3.2", "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
            txtBox2.Text = wsPreValProd.PreValidarFactura(txtBox1.Text, "3.2", "D23B4016-3C41-41DB-93EA-5A92A3B5EDB7")
        Catch ex As Exception
            txtBox2.Text = ex.ToString
        End Try
    End Sub


    Private Sub Form1_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

    End Sub

    Private Sub btnConsulta_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnConsulta.Click
        Dim ServicioBeta As ENDORSEBETA.servicioValidacionSoapClient

        Try
            ServicioBeta = New ENDORSEBETA.servicioValidacionSoapClient
            txtBox2.Text = ServicioBeta.consultaValidaciones("2624FBDE-E68F-4B98-BB27-67F902E6556B", "2012-09-12", "2012-09-14")

        Catch ex As Exception

        End Try

    End Sub

End Class
