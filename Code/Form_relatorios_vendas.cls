VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_relatorios_vendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btn_ven_cliente_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenReport "vendas", acViewReport
End Sub

Private Sub btn_ven_diaria_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenReport "rel_vendas_dia", acViewReport
End Sub

Private Sub btn_ven_per_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenReport "rel_venda_per", acViewReport
End Sub
