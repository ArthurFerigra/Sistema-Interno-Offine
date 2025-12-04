VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_area_adm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Private Sub Access_ApplicationOpen()
DoCmd.OpenForm "area_login"
DoCmd.ShowToolbar "Ribbon", acToolbarYes
Option Compare Database

Private Sub btn_add_prod_Click()
DoCmd.OpenForm "cadastro_produtos", acNormal
DoCmd.Close acForm, Me.Name
End Sub

Private Sub btn_atualizar_prod_Click()
DoCmd.OpenForm "cadastro_produtos", acNormal
DoCmd.Close acForm, Me.Name
End Sub

Private Sub btn_cadastro_Click()
DoCmd.OpenForm "cadastro_clientes", acNormal
DoCmd.Close acForm, "area_adm"
End Sub



Private Sub btn_estoque_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenReport "estoque", acViewReport
End Sub

Private Sub btn_rel_clientes_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenReport "rel_clientes", acViewReport
End Sub

Private Sub btn_rel_vendas_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenForm "relatorios_vendas"
End Sub

Private Sub btn_vendas_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenForm "vendas"
End Sub

Private Sub Comando0_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenReport "vendas", acViewReport
End Sub

Private Sub Comando10_Click()
DoCmd.OpenForm "cadastro_adm", acNormal
DoCmd.Close acForm, Me.Name
End Sub
Private Sub Comando19_Click()
DoCmd.OpenForm "area_login", acNormal
DoEvents

DoCmd.Close acForm, Me.Name
DoEvents
    
DoCmd.SelectObject acForm, "area_login", True
DoCmd.RunCommand acCmdAppMinimize
End Sub

