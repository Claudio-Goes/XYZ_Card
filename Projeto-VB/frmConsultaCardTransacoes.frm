VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmConsultaCardTransacoes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Transações"
   ClientHeight    =   7170
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   13065
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7170
   ScaleWidth      =   13065
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameNav 
      Caption         =   "Comandos:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   840
      Left            =   120
      TabIndex        =   12
      Top             =   4680
      Width           =   12855
      Begin VB.CommandButton cmdInicio 
         Caption         =   "Início"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   16
         Top             =   280
         Width           =   1455
      End
      Begin VB.CommandButton cmdAnterior 
         Caption         =   "<<"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3880
         TabIndex        =   15
         Top             =   280
         Width           =   1455
      End
      Begin VB.CommandButton cmdProximo 
         Caption         =   ">>"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7640
         TabIndex        =   14
         Top             =   280
         Width           =   1455
      End
      Begin VB.CommandButton cmdUltimo 
         Caption         =   "Último"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   11400
         TabIndex        =   13
         Top             =   280
         Width           =   1335
      End
      Begin VB.Label lblreg 
         Caption         =   "Label1"
         Height          =   255
         Left            =   11520
         TabIndex        =   24
         Top             =   360
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblPag 
         AutoSize        =   -1  'True
         Caption         =   "Pag."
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
         Left            =   6240
         TabIndex        =   17
         Top             =   370
         Width           =   405
      End
   End
   Begin VB.PictureBox picButtons 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   13065
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   6555
      Width           =   13065
      Begin VB.CommandButton cmdSair 
         Height          =   550
         Left            =   1200
         Picture         =   "frmConsultaCardTransacoes.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Sair"
         Top             =   0
         Width           =   550
      End
      Begin VB.CommandButton cmdLocalizar 
         Height          =   550
         Left            =   600
         Picture         =   "frmConsultaCardTransacoes.frx":043D
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Localiza Registro"
         Top             =   0
         Width           =   550
      End
      Begin VB.CommandButton cmdNew 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   550
         Left            =   0
         Picture         =   "frmConsultaCardTransacoes.frx":08BA
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cria Novo Registro"
         Top             =   0
         Width           =   550
      End
   End
   Begin VB.Frame FrameFiltros 
      Caption         =   "Filtros:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   960
      Left            =   120
      TabIndex        =   2
      Top             =   5520
      Width           =   12855
      Begin VB.ComboBox cboSatusTransacao 
         Height          =   315
         ItemData        =   "frmConsultaCardTransacoes.frx":223C
         Left            =   5280
         List            =   "frmConsultaCardTransacoes.frx":223E
         Style           =   2  'Dropdown List
         TabIndex        =   22
         ToolTipText     =   "Status da Transação"
         Top             =   480
         Width           =   1605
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
         Left            =   2700
         TabIndex        =   20
         ToolTipText     =   "Valor da transação"
         Top             =   480
         Width           =   2445
      End
      Begin VB.TextBox txtNumeroCartao 
         Height          =   315
         Left            =   120
         TabIndex        =   6
         ToolTipText     =   "Número do Cartão"
         Top             =   480
         Width           =   2445
      End
      Begin VB.Frame Frame1 
         Caption         =   "Período Transação: "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   735
         Left            =   6960
         TabIndex        =   3
         Top             =   120
         Width           =   5775
         Begin VB.TextBox txtDtFinal 
            Height          =   315
            Left            =   3960
            TabIndex        =   19
            ToolTipText     =   "Preencha a data da transação utilizando esse formato. ""DD/MM/AAAA HH:MM:SS""  Exp.: 01/05/2025 15:04:37"
            Top             =   285
            Width           =   1725
         End
         Begin VB.TextBox txtDtInic 
            Height          =   315
            Left            =   1200
            TabIndex        =   18
            ToolTipText     =   "Preencha a data da transação utilizando esse formato. ""DD/MM/AAAA HH:MM:SS""  Exp.: 01/05/2025 15:04:37"
            Top             =   285
            Width           =   1725
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Data Inicial:"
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
            Left            =   120
            TabIndex        =   5
            Top             =   345
            Width           =   1050
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Data Final:"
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
            Left            =   3000
            TabIndex        =   4
            Top             =   345
            Width           =   945
         End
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
         Left            =   5280
         TabIndex        =   23
         Top             =   225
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
         Left            =   2700
         TabIndex        =   21
         Top             =   225
         Width           =   510
      End
      Begin VB.Label lblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "Número do Cartão: "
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
         Left            =   120
         TabIndex        =   7
         Top             =   225
         Width           =   1650
      End
   End
   Begin VB.Frame FrameData 
      Height          =   4695
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   12855
      Begin MSDataGridLib.DataGrid dtgTransacoes 
         Height          =   4335
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   12615
         _ExtentX        =   22251
         _ExtentY        =   7646
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmConsultaCardTransacoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private rs As ADODB.Recordset
Private rsAUX As ADODB.Recordset
Const PAGE_SIZE = 16
Dim reg As Integer
Dim novaPagina As Long
Dim sFiltro As String
Dim bInicio As Boolean

Private Sub cmdLocalizar_Click()
    
    If txtNumeroCartao.Text = "" And txtValorTransacao.Text = "" And cboSatusTransacao.ListIndex = 3 And txtDtInic.Text = "" And txtDtFinal.Text = "" Then

        MsgBox "Selecione pelo menos um filtro para pesquisar.", vbInformation, "Atenção:"
        Exit Sub
        
    End If
        
    
    AtualizaGrid
    
End Sub

Private Sub cmdNew_Click()

    Me.MousePointer = vbHourglass

    frmCadastroCardTransacoes.blNovo = True
    frmCadastroCardTransacoes.Show vbModal
    
    If rs.RecordCount > 0 Then
    
        AtualizaGrid
        
    End If
    
    Me.MousePointer = vbDefault

End Sub

Private Sub cmdSair_Click()
    Unload Me
End Sub

Private Sub dtgTransacoes_DblClick()

    Dim nCod As Integer
    
    
    If rs.RecordCount > 0 Then
    
        nCod = dtgTransacoes.Columns(0).CellText(dtgTransacoes.Bookmark)
    
        frmCadastroCardTransacoes.blNovo = False
        frmCadastroCardTransacoes.nCod = nCod
        frmCadastroCardTransacoes.Show vbModal
    
        AtualizaGrid
    
    End If
    
    
End Sub

Private Sub Form_Load()
    
    cboSatusTransacao.AddItem "Aprovada", 0
    cboSatusTransacao.AddItem "Pendente", 1
    cboSatusTransacao.AddItem "Cancelada", 2
    cboSatusTransacao.AddItem "", 3
    cboSatusTransacao.ListIndex = 3
    
    bInicio = True
       
    AtualizaGrid
    
    bInicio = False
    
    FormataGrid
    
    reg = PAGE_SIZE
    lblreg.Caption = reg

End Sub

Private Function PaginarRecordset(recset As ADODB.Recordset) As ADODB.Recordset

    Dim x As Long
    Dim fld As Object
    Dim origPage As Long
    
    origPage = IIf(recset.AbsolutePage > 0, recset.AbsolutePage, 1)
    
    With rsAUX
    
        If .State = adStateOpen Then
            .Close
        End If
        
        .Fields.Append "ID", adBigInt, 8, 32784
        .Fields.Append "NumCartao", adBigInt, 19, 24
        .Fields.Append "Valor", adDouble, 19, 24
        .Fields.Append "Data", adDate, 16, 24
        .Fields.Append "Desc", adVarChar, 255, 8
        .Fields.Append "Status", adBSTR, 1, 24
        
        .Open
        
        For x = 1 To PAGE_SIZE
        
            If recset.EOF Then
                Exit For
            End If
            
            .AddNew
            
            rsAUX("ID") = recset("ID")
            rsAUX("NumCartao") = recset("NumCartao")
            rsAUX("Valor") = recset("Valor")
            rsAUX("Data") = recset("Data")
            rsAUX("Desc") = recset("Desc")
            rsAUX("Status") = recset("Status")
            
            .Update
            
            recset.MoveNext
        
        Next x
        
        If bInicio = False Then
        
            .MoveFirst
            recset.AbsolutePage = origPage
            lblPag.Caption = rs.AbsolutePage & "/" & rs.PageCount
            
        Else
        
            lblPag.Caption = "0/0"
        
        End If
    
        
    End With
    
    Set PaginarRecordset = rsAUX

End Function

Private Sub cmdAnterior_Click()

    novaPagina = rs.AbsolutePage - 1
    reg = reg - PAGE_SIZE
    
    If reg < PAGE_SIZE Then
        reg = PAGE_SIZE
    End If
    
    lblreg.Caption = reg
    If novaPagina < 1 Or novaPagina > rs.PageCount Then
        Exit Sub
    End If

    rs.AbsolutePage = novaPagina
    Set dtgTransacoes.DataSource = PaginarRecordset(rs)
    FormataGrid
    
End Sub

Private Sub cmdInicio_Click()

    novaPagina = 1
    reg = PAGE_SIZE
    lblreg.Caption = reg
    
    If novaPagina < 1 Or novaPagina > rs.PageCount Then
        Exit Sub
    End If

    rs.AbsolutePage = novaPagina
    Set dtgTransacoes.DataSource = PaginarRecordset(rs)
    FormataGrid
    
End Sub

Private Sub cmdProximo_Click()

    novaPagina = rs.AbsolutePage + 1
    reg = reg + PAGE_SIZE
    
    If reg > rs.RecordCount Then
        reg = rs.RecordCount
    End If
    
    lblreg.Caption = reg
    
    If novaPagina < 1 Or novaPagina > rs.PageCount Then
        Exit Sub
    End If
    
    rs.AbsolutePage = novaPagina
    Set dtgTransacoes.DataSource = PaginarRecordset(rs)
    FormataGrid
    
End Sub

Private Sub cmdUltimo_Click()

    novaPagina = rs.PageCount
    reg = rs.RecordCount
    lblreg.Caption = reg
    
    If novaPagina < 1 Or novaPagina > rs.PageCount Then
        Exit Sub
    End If
    
    rs.AbsolutePage = novaPagina
    Set dtgTransacoes.DataSource = PaginarRecordset(rs)
    FormataGrid
    
End Sub

Sub FormataGrid()

    Dim x As Integer
    
    With dtgTransacoes
               
        '.Cols = 6
        ' set grid's column widths
        .Columns(0).Width = 1800 'Cod
        .Columns(1).Width = 1800 'NumCartao
        .Columns(2).Width = 2000 'Valor
        .Columns(3).Width = 2000 'Data
        .Columns(4).Width = 3500 'Desc
        .Columns(5).Width = 1050 'Status

        .Columns(0).Alignment = dbgCenter
        .Columns(1).Alignment = dbgCenter
        .Columns(2).Alignment = dbgRight
        .Columns(3).Alignment = dbgCenter
        .Columns(4).Alignment = dbgLeft
        .Columns(5).Alignment = dbgCenter
        
        .Columns(2).NumberFormat = "#,###,##0.00"
        
        For x = 0 To .Columns.Count - 1
        
            .Columns(x).Locked = True
        
        Next x
        
        .Refresh
    
    End With

End Sub

Sub AtualizaGrid()

    Dim sSQL As String
    Dim bRegistros As Boolean
    
    Set rsAUX = New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sSQL = " SELECT A.Id_Transacao AS ID, A.Numero_Cartao AS NumCartao, A.Valor_Transacao AS Valor, CONVERT(VARCHAR(10),A.Data_Transacao,103) + ' ' + CONVERT(VARCHAR(10),A.Data_Transacao,108) AS Data, "
    sSQL = sSQL & " A.Descricao AS 'Desc', CASE A.Status_Transacao WHEN 0 THEN 'Aprovada' WHEN 1 THEN 'Pendente' "
    sSQL = sSQL & " WHEN 2 THEN 'Cancelada' END AS Status FROM tb_card_transacoes A "
    
    RecuperaFiltro

    sSQL = sSQL & sFiltro
    
    With rs
    
        .CursorLocation = adUseClient
        .PageSize = PAGE_SIZE
        .Properties("Initial Fetch Size") = PAGE_SIZE
        .Open sSQL, cnSQL, adOpenForwardOnly, adLockOptimistic
        Set dtgTransacoes.DataSource = PaginarRecordset(rs)
        FormataGrid
        
    End With
    
    bRegistros = IIf(rs.RecordCount = 0, False, True)
    
    cmdInicio.Enabled = bRegistros
    cmdAnterior.Enabled = bRegistros
    cmdProximo.Enabled = bRegistros
    cmdUltimo.Enabled = bRegistros
    lblPag.Visible = bRegistros
    
End Sub

Private Sub RecuperaFiltro()
    
    sFiltro = ""
    
    If bInicio = True Then
        
        sFiltro = " WHERE 1 = 0 "
        Exit Sub
        
    End If
    
    If Not txtNumeroCartao.Text = "" And IsNumeric(txtNumeroCartao.Text) = True Then

        sFiltro = " WHERE A.Numero_Cartao = " & txtNumeroCartao.Text & " "
        
    End If
    
    
    If Not txtValorTransacao.Text = "" And IsNumeric(txtValorTransacao.Text) = True Then
    
        sFiltro = sFiltro & IIf(sFiltro <> "", " AND ", " WHERE ") & " A.Valor_Transacao = " & Replace(Replace(txtValorTransacao.Text, ".", ""), ",", ".") & " "
        
    End If
    
    If cboSatusTransacao.ListIndex < 3 Then
    
        sFiltro = sFiltro & IIf(sFiltro <> "", " AND ", " WHERE ") & " A.Status_Transacao = " & Str(cboSatusTransacao.ListIndex) & " "
        
    End If

    If txtDtInic.Text <> "" Or txtDtFinal.Text <> "" Then

        If Valida_Data(txtDtInic) = True And Valida_Data(txtDtFinal) = True Then
        
            sFiltro = sFiltro & IIf(sFiltro <> "", " AND ", " WHERE ") & " A.Data_Transacao BETWEEN CONVERT(DATETIME,'" & txtDtInic.Text & "',104) AND CONVERT(DATETIME,'" & txtDtFinal.Text & "',104) "
        
        End If

    End If
    
End Sub

Function Valida_Data(CaixaTexto As TextBox) As Boolean

    Dim sDataFormatada As String
    
    Valida_Data = True
    
    sDataFormatada = Format(CaixaTexto.Text, "General Date")

    If Not IsDate(sDataFormatada) = True Then

        MsgBox "Data inválida!" & vbNewLine & "Preencha utilizando esse formato: ""DD/MM/AAAA HH:MM:SS""  Exp.: 01/05/2025 15:04:37", vbCritical, "Atenção:"
        Valida_Data = False
        CaixaTexto.SetFocus
        Exit Function

    End If
    
    CaixaTexto.Text = sDataFormatada
    
End Function

