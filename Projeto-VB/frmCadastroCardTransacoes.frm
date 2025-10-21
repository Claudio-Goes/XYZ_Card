VERSION 5.00
Begin VB.Form frmCadastroCardTransacoes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de transações"
   ClientHeight    =   3240
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   11580
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3240
   ScaleWidth      =   11580
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picButtons 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   600
      Left            =   0
      ScaleHeight     =   600
      ScaleWidth      =   11580
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   2640
      Width           =   11580
      Begin VB.CommandButton cmdExcluir 
         Height          =   550
         Left            =   720
         Picture         =   "frmCadastroCardTransacoes.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Exclui Registro"
         Top             =   0
         Width           =   550
      End
      Begin VB.CommandButton cmdSair 
         Height          =   550
         Left            =   1320
         Picture         =   "frmCadastroCardTransacoes.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Sair"
         Top             =   0
         Width           =   550
      End
      Begin VB.CommandButton cmdGravar 
         Height          =   550
         Left            =   0
         Picture         =   "frmCadastroCardTransacoes.frx":0D07
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Grava Registro"
         Top             =   0
         Width           =   675
      End
   End
   Begin VB.Frame Frame8 
      Height          =   2595
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   11295
      Begin VB.ComboBox cboSatusTransacao 
         Height          =   315
         ItemData        =   "frmCadastroCardTransacoes.frx":19D1
         Left            =   240
         List            =   "frmCadastroCardTransacoes.frx":19D3
         Style           =   2  'Dropdown List
         TabIndex        =   4
         ToolTipText     =   "Status da Transação"
         Top             =   2040
         Width           =   3530
      End
      Begin VB.TextBox txtDescricao 
         Height          =   1000
         Left            =   3900
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         ToolTipText     =   "Texto no máximo 255 caracteres"
         Top             =   1344
         Width           =   7180
      End
      Begin VB.TextBox txtDataHoraTransacao 
         Height          =   315
         Left            =   240
         TabIndex        =   2
         ToolTipText     =   "Preencha a data da transação utilizando esse formato. ""DD/MM/AAAA HH:MM:SS""  Exp.: 01/05/2025 15:04:37"
         Top             =   1344
         Width           =   3525
      End
      Begin VB.TextBox txtIdTransacao 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   240
         Locked          =   -1  'True
         TabIndex        =   9
         ToolTipText     =   "Código da Transação"
         Top             =   648
         Width           =   3525
      End
      Begin VB.TextBox txtNumeroCartao 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3900
         MaxLength       =   16
         TabIndex        =   0
         ToolTipText     =   "Número do Cartão"
         Top             =   648
         Width           =   3525
      End
      Begin VB.TextBox txtValorTransacao 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7560
         TabIndex        =   1
         ToolTipText     =   "Valor da transação"
         Top             =   648
         Width           =   3525
      End
      Begin VB.Label lblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "Descrição:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3900
         TabIndex        =   15
         Top             =   1056
         Width           =   915
      End
      Begin VB.Label lblNumeroCartao 
         AutoSize        =   -1  'True
         Caption         =   "Número do Cartão:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3900
         TabIndex        =   14
         Top             =   360
         Width           =   1590
      End
      Begin VB.Label lblIdTransacao 
         AutoSize        =   -1  'True
         Caption         =   "Código da Transação:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   360
         Width           =   1875
      End
      Begin VB.Label lblStatusTransacao 
         AutoSize        =   -1  'True
         Caption         =   "Status:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1752
         Width           =   615
      End
      Begin VB.Label lblValor 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   7560
         TabIndex        =   11
         Top             =   360
         Width           =   510
      End
      Begin VB.Label lblDataTransacao 
         AutoSize        =   -1  'True
         Caption         =   "Data e Hora da Transação:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   1050
         Width           =   2325
      End
   End
End
Attribute VB_Name = "frmCadastroCardTransacoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCod As Integer
Public blNovo As Boolean
Dim sSQL As String


Private Sub Form_Load()
    
    cboSatusTransacao.AddItem "Aprovada", 0
    cboSatusTransacao.AddItem "Pendente", 1
    cboSatusTransacao.AddItem "Cancelada", 2
    
    If blNovo = True Then
    
        txtIdTransacao.Enabled = False
        cboSatusTransacao.ListIndex = 1
        cmdExcluir.Visible = False
    
    Else
    
        ObtemReg
    
    End If
       
End Sub

Private Sub cmdGravar_Click()

    Screen.MousePointer = vbHourglass

    If blNovo Then
    
        If Not ValidaDados Then
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        
        If Not InsereReg Then
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        
        Unload Me
        
    Else
    
        If Not ValidaDados Then
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        
        If Not GravaReg Then
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        
        Unload Me
        
    End If

    Screen.MousePointer = vbDefault

End Sub

Private Sub txtNumeroCartao_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(Chr$(KeyAscii)) And Not KeyAscii = 8 Then
          KeyAscii = 0
          Exit Sub
    End If
     
End Sub

Private Sub txtValorTransacao_KeyPress(KeyAscii As Integer)

    Select Case KeyAscii
    
      Case 8, 44, 46
      
        KeyAscii = IIf(KeyAscii = 46, 44, KeyAscii)
    
      Case Else
      
        If Not IsNumeric(Chr$(KeyAscii)) Then
            KeyAscii = 0
            Exit Sub
        End If
          
    End Select

    
End Sub

Private Sub txtValorTransacao_LostFocus()

    If InStr(1, txtValorTransacao.text, ",") > 0 Then
    
        If Len(Mid(txtValorTransacao.text, InStr(1, txtValorTransacao.text, ","))) > 3 Then
            MsgBox "Valor inválido!" & vbNewLine & "Utilize apenas duas casas decimais.", vbCritical, "Atenção:"
            txtValorTransacao.SetFocus
            Exit Sub
        End If
    
    End If

    txtValorTransacao.text = Format(txtValorTransacao.text, "#,###,##0.00")
    
End Sub

Private Sub cmdExcluir_Click()

    Dim sSQL As String
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
     
    Me.MousePointer = vbHourglass
    
    sSQL = " SELECT A.Status_Transacao FROM tb_card_transacoes A "
    sSQL = sSQL & " WHERE A.Id_Transacao = " & Str(nCod)
    
    rs.Open sSQL, cnSQL
    
    If Not (rs.EOF And rs.BOF) Then
        
        With rs
              
            If !Status_Transacao = 0 Then
            
                MsgBox "Transação ""Aprovada"" " & vbNewLine & "Não é possivel ser excluída! ", vbCritical, "Registro não pode ser excluído"
                Me.MousePointer = vbDefault
                Exit Sub
            
            End If
            
        End With
        
    End If
    
    On Error GoTo err_cmdExcluir
    
    Dim sMSX_AUX As String
    
    sMSX_AUX = "Tem certeza que deseja excluir o registro:" & vbNewLine & "Cód.: " & Str(nCod)
    sMSX_AUX = sMSX_AUX & " - Cartão: " & txtNumeroCartao.text & " - Valor: " & txtValorTransacao.text & " ?"
    
    If MsgBox(sMSX_AUX, vbQuestion + vbYesNo, "Confirmação de Exclusão") = vbYes Then
        sSQL = "Delete A FROM tb_card_transacoes A "
        sSQL = sSQL & " WHERE A.Id_Transacao = " & Str(nCod)
        cnSQL.Execute sSQL
          
    End If
    
    Me.MousePointer = vbDefault
    Unload Me
    Exit Sub
    
err_cmdExcluir:

    Dim erros As String
    Dim oErr As ADODB.Error
    
    MsgBox "Erro genérico - " & Err.Description
    For Each oErr In cnSQL.Errors
        erros = erros & oErr.Number & " - " & oErr.Description & vbCrLf
    Next oErr
    
    MsgBox erros
    EscreverLog "Erro de exclusão: " & erros
    Me.MousePointer = vbDefault


End Sub

Private Sub cmdSair_Click()
    Unload Me
End Sub

Function InsereReg() As Boolean

    InsereReg = True
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    On Error GoTo err_InsereReg
    
    sSQL = " SET NOCOUNT ON " '*** SEM ESSE PARAMETRO O COMANDO SCOPE_IDENTITY() NÃO FUNCIONA NO VB6 ***
    sSQL = sSQL & " INSERT INTO tb_card_transacoes "
    sSQL = sSQL & " ( Numero_Cartao, "
    sSQL = sSQL & " Valor_Transacao, "
    sSQL = sSQL & " Data_Transacao, "
    sSQL = sSQL & " Descricao, "
    sSQL = sSQL & " Status_Transacao ) "
    sSQL = sSQL & " VALUES ( "
    sSQL = sSQL & "'" & txtNumeroCartao.text & "', " '*** Numero_Cartao ***
    sSQL = sSQL & Replace(Replace(txtValorTransacao.text, ".", ""), ",", ".") & ", " '*** Valor_Transacao ***
    sSQL = sSQL & " CONVERT(DATETIME,'" & txtDataHoraTransacao.text & "',104), " '*** Data_Transacao ***
    sSQL = sSQL & "'" & Replace(Trim(txtDescricao.text), "'", "") & "', " '*** Descricao ***
    sSQL = sSQL & Str(cboSatusTransacao.ListIndex) & ") " '*** Status_Transacao ***
    sSQL = sSQL & " SELECT scope_identity() AS COD  " '*** Retorno com o ID do registro inserido ***
    sSQL = sSQL & " SET NOCOUNT OFF " '*** SEM ESSE PARAMETRO O COMANDO SCOPE_IDENTITY() NÃO FUNCIONA NO VB6 ***
    
    Set rs = CriaRS(sSQL)
    
    If Not (rs.EOF And rs.BOF) Then
    
        With rs
                     
            nCod = !cod
            blNovo = False
            ObtemReg
            
       End With
       
    End If
    
    rs.Close
    Set rs = Nothing
    
    Exit Function

err_InsereReg:

    Dim erros As String
    InsereReg = False

    Dim oErr As ADODB.Error
    
    erros = Err.Number & " - " & Err.Description & vbCrLf
    For Each oErr In cnSQL.Errors
        If erros <> oErr.Number & " - " & oErr.Description & vbCrLf Then
            erros = erros & oErr.Number & " - " & oErr.Description & vbCrLf
        End If
    Next oErr
    
    MsgBox erros, vbCritical, "Erro de Inserção"
    MsgBox "Inserção de registro não executada!", vbCritical
    EscreverLog "Erro de Inserção: " & erros
    
End Function

Sub ObtemReg()

    Dim rs As ADODB.Recordset
    Dim bEditar As Boolean
    Set rs = New ADODB.Recordset
    On Error GoTo err_GravaReg

    sSQL = " SELECT A.Numero_Cartao, A.Valor_Transacao, CONVERT(VARCHAR(10),A.Data_Transacao,103) + ' ' + CONVERT(VARCHAR(10),A.Data_Transacao,108) AS Data_Transacao, "
    sSQL = sSQL & " A.Descricao, A.Status_Transacao "
    sSQL = sSQL & " FROM tb_card_transacoes A "
    sSQL = sSQL & " WHERE A.Id_Transacao = " & Str(nCod)
    
    rs.Open sSQL, cnSQL
    
    If Not (rs.EOF And rs.BOF) Then
    
        With rs
            
            txtIdTransacao.text = Str(nCod)
            txtIdTransacao.Enabled = True
            txtNumeroCartao.text = !Numero_Cartao
            txtValorTransacao.text = Format(!Valor_Transacao, "#,###,##0.00")
            txtDataHoraTransacao.text = !Data_Transacao
            txtDescricao.text = !Descricao
            cboSatusTransacao.ListIndex = !Status_Transacao
            bEditar = IIf(!Status_Transacao <> 0, True, False)
            cmdGravar.Enabled = bEditar
            txtNumeroCartao.Enabled = bEditar
            txtValorTransacao.Enabled = bEditar
            txtDataHoraTransacao.Enabled = bEditar
            txtDescricao.Enabled = bEditar
            cboSatusTransacao.Enabled = bEditar
            cmdExcluir.Visible = True
            
       End With
       
    End If
       
    rs.Close
    Set rs = Nothing
       
    Exit Sub
    
err_GravaReg:

    Dim erros As String
    Dim oErr As ADODB.Error
    
    erros = Err.Number & " - " & Err.Description & vbCrLf
    
    For Each oErr In cnSQL.Errors
        erros = erros & oErr.Number & " - " & oErr.Description & vbCrLf
    Next oErr
    
    MsgBox erros
    
End Sub

Function ValidaDados() As Boolean

    ValidaDados = True
                  
    If txtNumeroCartao.text = "" Or Len(txtNumeroCartao.text) < 16 Then
        MsgBox "Preencha o Número do Cartão corretamente!", vbCritical, "Validação de Dados"
        txtNumeroCartao.SetFocus
        ValidaDados = False
        Exit Function
    End If
    
    If txtValorTransacao.text = "" Or Not IsNumeric(txtValorTransacao.text) Then
        MsgBox "Preencha o Valor corretamente!", vbCritical, "Validação de Dados"
        txtValorTransacao.SetFocus
        ValidaDados = False
        Exit Function
    End If
    
    If CDec(txtValorTransacao.text) <= 0 Then
        MsgBox "O campo Valor deve ser preenchido com um valor superior a zero!", vbCritical, "Validação de Dados"
        txtValorTransacao.SetFocus
        ValidaDados = False
        Exit Function
    End If
    
    If Valida_Data = False Then
        ValidaDados = False
        Exit Function
    End If
    
    If txtDescricao.text = "" Or Len(Trim(txtDescricao.text)) < 2 Then
        MsgBox "Preencha a descrição com alguma informação!", vbCritical, "Validação de Dados"
        txtDescricao.SetFocus
        ValidaDados = False
        Exit Function
    End If

    If IsNull(cboSatusTransacao.ListIndex) Or cboSatusTransacao.text = "" Then
        MsgBox "Informe o status da transação!", vbCritical, "Validação de Dados"
        cboFuncionario.SetFocus
        ValidaDados = False
        Exit Function
    End If
 
End Function

Function Valida_Data() As Boolean

    Dim sDataSemFormatacao As String
    Dim sDataFormatada As String
    
    Valida_Data = True
    
    '********************************************************************************
    '********************************************************************************
    '******** Evita que o ajuste automático do format mm/dd/yyyy para dd/mm/yyyy ****
    '******** não seja percebido pelo usuário caso aja um erro de digitação *********
    '********************************************************************************
    '********************************************************************************
    
    sDataSemFormatacao = txtDataHoraTransacao.text
    sDataFormatada = Format(txtDataHoraTransacao.text, "General Date")

    If IsDate(sDataFormatada) = True Then

        If Mid(sDataSemFormatacao, 1, 10) <> Mid(sDataFormatada, 1, 10) Or Mid(txtDataHoraTransacao.text, 12) = "" Then

            MsgBox "Data ou Hora inválida!" & vbNewLine & "Preencha utilizando esse formato: ""DD/MM/AAAA HH:MM:SS""  Exp.: 01/05/2025 15:04:37", vbCritical, "Atenção:"
            Valida_Data = False
            Exit Function

        End If

        txtDataHoraTransacao.text = Format(txtDataHoraTransacao.text, "General Date")

    Else

        MsgBox "Data ou Hora inválida!" & vbNewLine & "Preencha utilizando esse formato: ""DD/MM/AAAA HH:MM:SS""  Exp.: 01/05/2025 15:04:37", vbCritical, "Atenção:"
        Valida_Data = False
        Exit Function

    End If
    
End Function

Function GravaReg() As Boolean

    GravaReg = True
    On Error GoTo err_GravaReg
    
    sSQL = " UPDATE tb_card_transacoes SET "
    sSQL = sSQL & " Numero_Cartao = '" & txtNumeroCartao.text & "', "
    sSQL = sSQL & " Valor_Transacao = " & Replace(Replace(txtValorTransacao.text, ".", ""), ",", ".") & ", "
    sSQL = sSQL & " Data_Transacao = " & " CONVERT(DATETIME,'" & txtDataHoraTransacao.text & "',104), "
    sSQL = sSQL & " Descricao = '" & Replace(Trim(txtDescricao.text), "'", "") & "', "
    sSQL = sSQL & " Status_Transacao = " & Str(cboSatusTransacao.ListIndex)
    sSQL = sSQL & " WHERE Id_Transacao = " & Str(nCod)
    cnSQL.Execute sSQL
    
    Exit Function
    
err_GravaReg:

    GravaReg = False
    If Err.Number = -2147467259 Or Err.Number = -2147217900 Then
        MsgBox "Registro com divergência!", vbCritical
        'Exit Function
    End If

    Dim erros As String
    Dim oErr As ADODB.Error
    
    erros = Err.Number & " - " & Err.Description & vbCrLf
    For Each oErr In cnSQL.Errors
        If erros <> oErr.Number & " - " & oErr.Description & vbCrLf Then
            erros = erros & oErr.Number & " - " & oErr.Description & vbCrLf
        End If
    Next oErr
    
    MsgBox erros
    MsgBox "Alteração de registro não executada!", vbCritical
    EscreverLog "Erro de Gravação: " & erros
    
End Function


