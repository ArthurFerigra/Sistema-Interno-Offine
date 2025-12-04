VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_cadastro_produtos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btn_voltar_Click()
DoCmd.Close acForm, Me.Name
End Sub

Private Sub btn_atualizar_Click()
sql = "UPDATE tb_produtos SET " & _
      "Preço_unitario = '" & Me.txt_valor & "', " & _
      "Marca = '" & Me.txt_marca & "', " & _
      "Cor = '" & Me.txt_cor & "', " & _
      "Categoria = '" & Me.cmb_categoria & "', " & _
      "Quantidade = '" & Me.txt_quant & "' " & _
      "WHERE Nome_Produto = '" & Me.txt_produto & "'"
      
DoCmd.SetWarnings False
DoCmd.RunSQL sql
DoCmd.SetWarnings True

MsgBox "Produto atualizado com sucesso!", vbInformation

End Sub

Private Sub btn_estoq_Click()
DoCmd.Close acForm, Me.Name
DoCmd.OpenReport "estoque", acViewReport
End Sub

Private Sub Form_Load()
conectar_banco
btn_excluir.Enabled = False
btn_gravar.Enabled = True
btn_atualizar.Enabled = True
    
cmb_categoria.RowSource = ""
cmb_categoria.AddItem "PAPELARIA"
cmb_categoria.AddItem "MATERIAL ESCOLAR"
cmb_categoria.AddItem "ESCRITÓRIO"
cmb_categoria.AddItem "ARTES"
cmb_categoria.AddItem "OUTROS"

End Sub
Private Sub btn_gravar_Click()
If IsNull(txt_produto) Or _
    IsNull(txt_marca) Or _
    IsNull(txt_cor) Or _
    IsNull(cmb_categoria) Or _
    IsNull(txt_valor) Or _
    IsNull(txt_quant) Then
    MsgBox ("Preencha todos os campos!"), vbExclamation + vbOKOnly, "ATENÇÃO"
    Exit Sub
Else
    sql = "select * from tb_produtos where Nome_produto='" & txt_produto & "'"
    validar_leitura
    If rs.EOF = False Then
        sql = "update tb_produtos set Marca = '" & txt_marca & "', " & _
                                                                    "Preco_unitario = '" & txt_valor & "', " & _
                                                                    "Quantidade = '" & txt_quant & "', Cor = '" & txt_cor & "', " & _
                                                                    "Categoria = '" & txt_categoria & "' where Nome_produto='" & txt_produto & "'"
        db.Execute (UCase(sql))
        
        MsgBox ("Dados alterados com sucesso!"), vbInformation + vbOKOnly, "ATENÇÃO"
    Else
sql = "INSERT INTO tb_produtos (Nome_produto, Marca, Preço_unitario, Quantidade, Cor, Categoria) VALUES (" & _
                                                                                    "'" & txt_produto & "', " & _
                                                                                    "'" & txt_marca & "', " & _
                                                                                    txt_valor & ", " & _
                                                                                    txt_quant & ", " & _
                                                                                    "'" & txt_cor & "', " & _
                                                                                    "'" & cmb_categoria & "')"

    db.Execute (UCase(sql))
    MsgBox ("Produto cadastrado com sucesso"), vbInformation + vbOKOnly, "AVISO"
    limpar_cadastro
    End If
End If
End Sub

Private Sub Imagem19_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "area_adm"
End Sub

Private Sub btn_excluir_Click()
resp = MsgBox("Deseja realmente excluir?", vbQuestion + vbYesNo, "AVISO")
    If resp = vbYes Then
        sql = "delete * from tb_produtos where Nome_Produto='" & txt_produto & "'"
        db.Execute (sql)
        MsgBox ("Registro excluído com sucesso!"), vbInformation + vbOKOnly, "AVISO"
        limpar_cadastro
    End If
End Sub

Private Sub txt_produto_AfterUpdate()
sql = "select * from tb_produtos where Nome_produto='" & txt_produto.Value & "'"
validar_leitura
If rs.EOF = False Then
    txt_marca = rs.Fields(2).Value
    txt_valor = rs.Fields(3).Value
    txt_quant = rs.Fields(4).Value
    txt_cor = rs.Fields(5).Value
    cmb_categoria = rs.Fields(6).Value
    txt_produto.SetFocus
    btn_excluir.Enabled = True
End If
End Sub
