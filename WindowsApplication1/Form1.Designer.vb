<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Form1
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
        Me.TableLayoutPanel1 = New System.Windows.Forms.TableLayoutPanel()
        Me.Panel1 = New System.Windows.Forms.Panel()
        Me.txtBox1 = New System.Windows.Forms.RichTextBox()
        Me.Panel3 = New System.Windows.Forms.Panel()
        Me.Panel2 = New System.Windows.Forms.Panel()
        Me.txtBox2 = New System.Windows.Forms.RichTextBox()
        Me.Panel4 = New System.Windows.Forms.Panel()
        Me.Panel5 = New System.Windows.Forms.Panel()
        Me.btnPreValida = New System.Windows.Forms.Button()
        Me.Panel6 = New System.Windows.Forms.Panel()
        Me.btnConsulta = New System.Windows.Forms.Button()
        Me.btnPruebas = New System.Windows.Forms.Button()
        Me.GroupBox1 = New System.Windows.Forms.GroupBox()
        Me.rbServidor1 = New System.Windows.Forms.RadioButton()
        Me.rbUpgrade = New System.Windows.Forms.RadioButton()
        Me.rbBetaProd = New System.Windows.Forms.RadioButton()
        Me.rbBeta = New System.Windows.Forms.RadioButton()
        Me.rbPruebas = New System.Windows.Forms.RadioButton()
        Me.rbProd = New System.Windows.Forms.RadioButton()
        Me.rbLocal = New System.Windows.Forms.RadioButton()
        Me.rbtCBB = New System.Windows.Forms.RadioButton()
        Me.rbtCFDI = New System.Windows.Forms.RadioButton()
        Me.rbtCFD = New System.Windows.Forms.RadioButton()
        Me.btnValidar = New System.Windows.Forms.Button()
        Me.TableLayoutPanel1.SuspendLayout()
        Me.Panel1.SuspendLayout()
        Me.Panel2.SuspendLayout()
        Me.Panel5.SuspendLayout()
        Me.Panel6.SuspendLayout()
        Me.GroupBox1.SuspendLayout()
        Me.SuspendLayout()
        '
        'TableLayoutPanel1
        '
        Me.TableLayoutPanel1.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.TableLayoutPanel1.ColumnCount = 3
        Me.TableLayoutPanel1.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 50.0!))
        Me.TableLayoutPanel1.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 158.0!))
        Me.TableLayoutPanel1.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 50.0!))
        Me.TableLayoutPanel1.Controls.Add(Me.Panel1, 0, 1)
        Me.TableLayoutPanel1.Controls.Add(Me.Panel3, 0, 0)
        Me.TableLayoutPanel1.Controls.Add(Me.Panel2, 2, 1)
        Me.TableLayoutPanel1.Controls.Add(Me.Panel4, 2, 0)
        Me.TableLayoutPanel1.Controls.Add(Me.Panel5, 1, 0)
        Me.TableLayoutPanel1.Controls.Add(Me.Panel6, 1, 1)
        Me.TableLayoutPanel1.Location = New System.Drawing.Point(1, -2)
        Me.TableLayoutPanel1.Name = "TableLayoutPanel1"
        Me.TableLayoutPanel1.RowCount = 2
        Me.TableLayoutPanel1.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 30.0!))
        Me.TableLayoutPanel1.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100.0!))
        Me.TableLayoutPanel1.Size = New System.Drawing.Size(791, 509)
        Me.TableLayoutPanel1.TabIndex = 0
        '
        'Panel1
        '
        Me.Panel1.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.Panel1.Controls.Add(Me.txtBox1)
        Me.Panel1.Location = New System.Drawing.Point(3, 33)
        Me.Panel1.Name = "Panel1"
        Me.Panel1.Size = New System.Drawing.Size(310, 473)
        Me.Panel1.TabIndex = 0
        '
        'txtBox1
        '
        Me.txtBox1.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.txtBox1.Location = New System.Drawing.Point(3, 3)
        Me.txtBox1.Name = "txtBox1"
        Me.txtBox1.Size = New System.Drawing.Size(305, 467)
        Me.txtBox1.TabIndex = 0
        Me.txtBox1.Text = ""
        '
        'Panel3
        '
        Me.Panel3.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.Panel3.Location = New System.Drawing.Point(3, 3)
        Me.Panel3.Name = "Panel3"
        Me.Panel3.Size = New System.Drawing.Size(310, 24)
        Me.Panel3.TabIndex = 2
        '
        'Panel2
        '
        Me.Panel2.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.Panel2.Controls.Add(Me.txtBox2)
        Me.Panel2.Location = New System.Drawing.Point(477, 33)
        Me.Panel2.Name = "Panel2"
        Me.Panel2.Size = New System.Drawing.Size(311, 473)
        Me.Panel2.TabIndex = 1
        '
        'txtBox2
        '
        Me.txtBox2.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.txtBox2.Location = New System.Drawing.Point(3, 3)
        Me.txtBox2.Name = "txtBox2"
        Me.txtBox2.Size = New System.Drawing.Size(306, 467)
        Me.txtBox2.TabIndex = 0
        Me.txtBox2.Text = ""
        '
        'Panel4
        '
        Me.Panel4.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.Panel4.Location = New System.Drawing.Point(477, 3)
        Me.Panel4.Name = "Panel4"
        Me.Panel4.Size = New System.Drawing.Size(311, 24)
        Me.Panel4.TabIndex = 3
        '
        'Panel5
        '
        Me.Panel5.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.Panel5.Controls.Add(Me.btnPreValida)
        Me.Panel5.Location = New System.Drawing.Point(319, 3)
        Me.Panel5.Name = "Panel5"
        Me.Panel5.Size = New System.Drawing.Size(152, 24)
        Me.Panel5.TabIndex = 4
        '
        'btnPreValida
        '
        Me.btnPreValida.Location = New System.Drawing.Point(20, 1)
        Me.btnPreValida.Name = "btnPreValida"
        Me.btnPreValida.Size = New System.Drawing.Size(75, 23)
        Me.btnPreValida.TabIndex = 0
        Me.btnPreValida.Text = "PreValida!"
        Me.btnPreValida.UseVisualStyleBackColor = True
        '
        'Panel6
        '
        Me.Panel6.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.Panel6.Controls.Add(Me.btnConsulta)
        Me.Panel6.Controls.Add(Me.btnPruebas)
        Me.Panel6.Controls.Add(Me.GroupBox1)
        Me.Panel6.Controls.Add(Me.rbtCBB)
        Me.Panel6.Controls.Add(Me.rbtCFDI)
        Me.Panel6.Controls.Add(Me.rbtCFD)
        Me.Panel6.Controls.Add(Me.btnValidar)
        Me.Panel6.Location = New System.Drawing.Point(319, 33)
        Me.Panel6.Name = "Panel6"
        Me.Panel6.Size = New System.Drawing.Size(152, 473)
        Me.Panel6.TabIndex = 5
        '
        'btnConsulta
        '
        Me.btnConsulta.Location = New System.Drawing.Point(20, 404)
        Me.btnConsulta.Name = "btnConsulta"
        Me.btnConsulta.Size = New System.Drawing.Size(75, 23)
        Me.btnConsulta.TabIndex = 6
        Me.btnConsulta.Text = "Consulta"
        Me.btnConsulta.UseVisualStyleBackColor = True
        '
        'btnPruebas
        '
        Me.btnPruebas.Location = New System.Drawing.Point(20, 365)
        Me.btnPruebas.Name = "btnPruebas"
        Me.btnPruebas.Size = New System.Drawing.Size(75, 23)
        Me.btnPruebas.TabIndex = 5
        Me.btnPruebas.Text = "Otro"
        Me.btnPruebas.UseVisualStyleBackColor = True
        '
        'GroupBox1
        '
        Me.GroupBox1.Controls.Add(Me.rbServidor1)
        Me.GroupBox1.Controls.Add(Me.rbUpgrade)
        Me.GroupBox1.Controls.Add(Me.rbBetaProd)
        Me.GroupBox1.Controls.Add(Me.rbBeta)
        Me.GroupBox1.Controls.Add(Me.rbPruebas)
        Me.GroupBox1.Controls.Add(Me.rbProd)
        Me.GroupBox1.Controls.Add(Me.rbLocal)
        Me.GroupBox1.Location = New System.Drawing.Point(3, 148)
        Me.GroupBox1.Name = "GroupBox1"
        Me.GroupBox1.Size = New System.Drawing.Size(146, 200)
        Me.GroupBox1.TabIndex = 4
        Me.GroupBox1.TabStop = False
        Me.GroupBox1.Text = "Ambiente"
        '
        'rbServidor1
        '
        Me.rbServidor1.AutoSize = True
        Me.rbServidor1.Location = New System.Drawing.Point(7, 170)
        Me.rbServidor1.Name = "rbServidor1"
        Me.rbServidor1.Size = New System.Drawing.Size(70, 17)
        Me.rbServidor1.TabIndex = 6
        Me.rbServidor1.TabStop = True
        Me.rbServidor1.Text = "Servidor1"
        Me.rbServidor1.UseVisualStyleBackColor = True
        '
        'rbUpgrade
        '
        Me.rbUpgrade.AutoSize = True
        Me.rbUpgrade.Location = New System.Drawing.Point(7, 45)
        Me.rbUpgrade.Name = "rbUpgrade"
        Me.rbUpgrade.Size = New System.Drawing.Size(125, 17)
        Me.rbUpgrade.TabIndex = 5
        Me.rbUpgrade.TabStop = True
        Me.rbUpgrade.Text = "Local (v1.1) Upgrade"
        Me.rbUpgrade.UseVisualStyleBackColor = True
        '
        'rbBetaProd
        '
        Me.rbBetaProd.AutoSize = True
        Me.rbBetaProd.Location = New System.Drawing.Point(7, 120)
        Me.rbBetaProd.Name = "rbBetaProd"
        Me.rbBetaProd.Size = New System.Drawing.Size(77, 17)
        Me.rbBetaProd.TabIndex = 4
        Me.rbBetaProd.TabStop = True
        Me.rbBetaProd.Text = "Prod (v2.0)"
        Me.rbBetaProd.UseVisualStyleBackColor = True
        '
        'rbBeta
        '
        Me.rbBeta.AutoSize = True
        Me.rbBeta.Location = New System.Drawing.Point(7, 95)
        Me.rbBeta.Name = "rbBeta"
        Me.rbBeta.Size = New System.Drawing.Size(81, 17)
        Me.rbBeta.TabIndex = 3
        Me.rbBeta.TabStop = True
        Me.rbBeta.Text = "Local (v2.0)"
        Me.rbBeta.UseVisualStyleBackColor = True
        '
        'rbPruebas
        '
        Me.rbPruebas.AutoSize = True
        Me.rbPruebas.Location = New System.Drawing.Point(7, 145)
        Me.rbPruebas.Name = "rbPruebas"
        Me.rbPruebas.Size = New System.Drawing.Size(64, 17)
        Me.rbPruebas.TabIndex = 2
        Me.rbPruebas.TabStop = True
        Me.rbPruebas.Text = "Pruebas"
        Me.rbPruebas.UseVisualStyleBackColor = True
        '
        'rbProd
        '
        Me.rbProd.AutoSize = True
        Me.rbProd.Location = New System.Drawing.Point(7, 70)
        Me.rbProd.Name = "rbProd"
        Me.rbProd.Size = New System.Drawing.Size(77, 17)
        Me.rbProd.TabIndex = 1
        Me.rbProd.Text = "Prod (v1.1)"
        Me.rbProd.UseVisualStyleBackColor = True
        '
        'rbLocal
        '
        Me.rbLocal.AutoSize = True
        Me.rbLocal.Checked = True
        Me.rbLocal.Location = New System.Drawing.Point(7, 20)
        Me.rbLocal.Name = "rbLocal"
        Me.rbLocal.Size = New System.Drawing.Size(126, 17)
        Me.rbLocal.TabIndex = 0
        Me.rbLocal.TabStop = True
        Me.rbLocal.Text = "Local (v1.0)-Obsoleto"
        Me.rbLocal.UseVisualStyleBackColor = True
        '
        'rbtCBB
        '
        Me.rbtCBB.AutoSize = True
        Me.rbtCBB.Location = New System.Drawing.Point(34, 101)
        Me.rbtCBB.Name = "rbtCBB"
        Me.rbtCBB.Size = New System.Drawing.Size(46, 17)
        Me.rbtCBB.TabIndex = 3
        Me.rbtCBB.Text = "CBB"
        Me.rbtCBB.UseVisualStyleBackColor = True
        '
        'rbtCFDI
        '
        Me.rbtCFDI.AutoSize = True
        Me.rbtCFDI.Location = New System.Drawing.Point(33, 78)
        Me.rbtCFDI.Name = "rbtCFDI"
        Me.rbtCFDI.Size = New System.Drawing.Size(49, 17)
        Me.rbtCFDI.TabIndex = 2
        Me.rbtCFDI.Text = "CFDI"
        Me.rbtCFDI.UseVisualStyleBackColor = True
        '
        'rbtCFD
        '
        Me.rbtCFD.AutoSize = True
        Me.rbtCFD.Checked = True
        Me.rbtCFD.Location = New System.Drawing.Point(34, 55)
        Me.rbtCFD.Name = "rbtCFD"
        Me.rbtCFD.Size = New System.Drawing.Size(46, 17)
        Me.rbtCFD.TabIndex = 1
        Me.rbtCFD.TabStop = True
        Me.rbtCFD.Text = "CFD"
        Me.rbtCFD.UseVisualStyleBackColor = True
        '
        'btnValidar
        '
        Me.btnValidar.Location = New System.Drawing.Point(20, 3)
        Me.btnValidar.Name = "btnValidar"
        Me.btnValidar.Size = New System.Drawing.Size(75, 25)
        Me.btnValidar.TabIndex = 0
        Me.btnValidar.Text = "Validar!"
        Me.btnValidar.UseVisualStyleBackColor = True
        '
        'Form1
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.White
        Me.ClientSize = New System.Drawing.Size(792, 508)
        Me.Controls.Add(Me.TableLayoutPanel1)
        Me.Name = "Form1"
        Me.Text = "Validador"
        Me.TableLayoutPanel1.ResumeLayout(False)
        Me.Panel1.ResumeLayout(False)
        Me.Panel2.ResumeLayout(False)
        Me.Panel5.ResumeLayout(False)
        Me.Panel6.ResumeLayout(False)
        Me.Panel6.PerformLayout()
        Me.GroupBox1.ResumeLayout(False)
        Me.GroupBox1.PerformLayout()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents TableLayoutPanel1 As System.Windows.Forms.TableLayoutPanel
    Friend WithEvents Panel1 As System.Windows.Forms.Panel
    Friend WithEvents Panel2 As System.Windows.Forms.Panel
    Friend WithEvents Panel3 As System.Windows.Forms.Panel
    Friend WithEvents Panel4 As System.Windows.Forms.Panel
    Friend WithEvents txtBox1 As System.Windows.Forms.RichTextBox
    Friend WithEvents txtBox2 As System.Windows.Forms.RichTextBox
    Friend WithEvents Panel5 As System.Windows.Forms.Panel
    Friend WithEvents Panel6 As System.Windows.Forms.Panel
    Friend WithEvents btnValidar As System.Windows.Forms.Button
    Friend WithEvents rbtCBB As System.Windows.Forms.RadioButton
    Friend WithEvents rbtCFDI As System.Windows.Forms.RadioButton
    Friend WithEvents rbtCFD As System.Windows.Forms.RadioButton
    Friend WithEvents GroupBox1 As System.Windows.Forms.GroupBox
    Friend WithEvents rbProd As System.Windows.Forms.RadioButton
    Friend WithEvents rbLocal As System.Windows.Forms.RadioButton
    Friend WithEvents rbPruebas As System.Windows.Forms.RadioButton
    Friend WithEvents btnPruebas As System.Windows.Forms.Button
    Friend WithEvents rbBeta As System.Windows.Forms.RadioButton
    Friend WithEvents btnPreValida As System.Windows.Forms.Button
    Friend WithEvents rbBetaProd As System.Windows.Forms.RadioButton
    Friend WithEvents btnConsulta As System.Windows.Forms.Button
    Friend WithEvents rbUpgrade As System.Windows.Forms.RadioButton
    Friend WithEvents rbServidor1 As System.Windows.Forms.RadioButton

End Class
