<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmPrincipal
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.Label1 = New System.Windows.Forms.Label
        Me.numIntentos = New System.Windows.Forms.NumericUpDown
        Me.dgvResultados = New System.Windows.Forms.DataGridView
        Me.btnIniciar = New System.Windows.Forms.Button
        Me.Label2 = New System.Windows.Forms.Label
        Me.lblTiempo = New System.Windows.Forms.Label
        CType(Me.numIntentos, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.dgvResultados, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(13, 29)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(80, 13)
        Me.Label1.TabIndex = 0
        Me.Label1.Text = "No de Intentos:"
        '
        'numIntentos
        '
        Me.numIntentos.Location = New System.Drawing.Point(99, 27)
        Me.numIntentos.Maximum = New Decimal(New Integer() {300, 0, 0, 0})
        Me.numIntentos.Minimum = New Decimal(New Integer() {1, 0, 0, 0})
        Me.numIntentos.Name = "numIntentos"
        Me.numIntentos.Size = New System.Drawing.Size(108, 20)
        Me.numIntentos.TabIndex = 1
        Me.numIntentos.Value = New Decimal(New Integer() {1, 0, 0, 0})
        '
        'dgvResultados
        '
        Me.dgvResultados.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
                    Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.dgvResultados.BackgroundColor = System.Drawing.Color.White
        Me.dgvResultados.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.dgvResultados.Location = New System.Drawing.Point(12, 72)
        Me.dgvResultados.Name = "dgvResultados"
        Me.dgvResultados.Size = New System.Drawing.Size(471, 158)
        Me.dgvResultados.TabIndex = 2
        '
        'btnIniciar
        '
        Me.btnIniciar.Anchor = CType((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnIniciar.Location = New System.Drawing.Point(408, 236)
        Me.btnIniciar.Name = "btnIniciar"
        Me.btnIniciar.Size = New System.Drawing.Size(75, 23)
        Me.btnIniciar.TabIndex = 3
        Me.btnIniciar.Text = "Iniciar"
        Me.btnIniciar.UseVisualStyleBackColor = True
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(242, 30)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(139, 13)
        Me.Label2.TabIndex = 4
        Me.Label2.Text = "Tiempo promedio (milisegs.):"
        '
        'lblTiempo
        '
        Me.lblTiempo.AutoSize = True
        Me.lblTiempo.Location = New System.Drawing.Point(388, 33)
        Me.lblTiempo.Name = "lblTiempo"
        Me.lblTiempo.Size = New System.Drawing.Size(13, 13)
        Me.lblTiempo.TabIndex = 5
        Me.lblTiempo.Text = "0"
        '
        'frmPrincipal
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(495, 270)
        Me.Controls.Add(Me.lblTiempo)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.btnIniciar)
        Me.Controls.Add(Me.dgvResultados)
        Me.Controls.Add(Me.numIntentos)
        Me.Controls.Add(Me.Label1)
        Me.Name = "frmPrincipal"
        Me.ShowIcon = False
        Me.Text = "Prueba de Stress WS Validación"
        CType(Me.numIntentos, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.dgvResultados, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents numIntentos As System.Windows.Forms.NumericUpDown
    Friend WithEvents dgvResultados As System.Windows.Forms.DataGridView
    Friend WithEvents btnIniciar As System.Windows.Forms.Button
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents lblTiempo As System.Windows.Forms.Label

End Class
